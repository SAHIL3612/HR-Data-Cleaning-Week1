"""
Week 1 Internship Assignment: Data Collection & Preparation
Generates HR_Raw_Dataset.xlsx (with realistic data-quality issues),
performs deterministic cleaning matching Power Query M transformations,
validates all rules, exports HR_Cleaned_Dataset.xlsx, and outputs
validation_summary.json for exact reporting.
"""

from __future__ import annotations

import json
import math
import random
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

BASE_DIR = Path(r"C:\Users\Lenovo\.gemini\antigravity\scratch\HR_Data_Cleaning_Week1")
RAW_XLSX = BASE_DIR / "HR_Raw_Dataset.xlsx"
CLEAN_XLSX = BASE_DIR / "HR_Cleaned_Dataset.xlsx"
SUMMARY_JSON = BASE_DIR / "validation_summary.json"

SEED = 42

# Canonical Department -> Job Roles & realistic base salary ranges (USD)
DEPT_ROLES: dict[str, list[tuple[str, int, int]]] = {
    "Human Resources": [
        ("HR Specialist", 52000, 68000),
        ("Talent Acquisition Lead", 65000, 85000),
        ("HR Manager", 80000, 105000),
        ("Compensation Analyst", 60000, 78000),
    ],
    "IT": [
        ("Software Engineer", 78000, 118000),
        ("Data Analyst", 68000, 95000),
        ("System Administrator", 64000, 88000),
        ("IT Support Specialist", 48000, 65000),
        ("DevOps Engineer", 90000, 128000),
    ],
    "Finance": [
        ("Financial Analyst", 65000, 88000),
        ("Accountant", 56000, 76000),
        ("Finance Manager", 90000, 120000),
        ("Payroll Specialist", 50000, 66000),
    ],
    "Sales": [
        ("Sales Executive", 52000, 78000),
        ("Account Manager", 64000, 92000),
        ("Sales Manager", 85000, 118000),
        ("Business Development Rep", 46000, 62000),
    ],
    "Marketing": [
        ("Marketing Coordinator", 48000, 64000),
        ("Digital Marketing Specialist", 58000, 78000),
        ("Content Strategist", 56000, 75000),
        ("Marketing Manager", 82000, 110000),
    ],
    "Operations": [
        ("Operations Analyst", 58000, 78000),
        ("Supply Chain Coordinator", 54000, 72000),
        ("Operations Manager", 82000, 112000),
        ("Quality Assurance Lead", 66000, 88000),
    ],
}

DEPT_ALIASES: dict[str, list[str]] = {
    "Human Resources": ["Human Resources", "HR", "hr", " human resources ", "H.R.", "Human Resource"],
    "IT": ["IT", "it", "Information Tech", "Info Tech", " IT ", "I.T."],
    "Finance": ["Finance", "finance", "FIN", "Fin", " finance "],
    "Sales": ["Sales", "SALES", "sales ", "Sales Dept"],
    "Marketing": ["Marketing", "marketing", "Mktg", "MKTG", " marketing "],
    "Operations": ["Operations", "operations", "OPS", "Ops", "Operations "],
}

ROLE_STANDARD_MAP: dict[str, str] = {
    "hr specialist": "HR Specialist",
    "talent acquisition lead": "Talent Acquisition Lead",
    "hr manager": "HR Manager",
    "compensation analyst": "Compensation Analyst",
    "software engineer": "Software Engineer",
    "softwrae engineer": "Software Engineer",
    "data analyst": "Data Analyst",
    "system administrator": "System Administrator",
    "sys admin": "System Administrator",
    "it support specialist": "IT Support Specialist",
    "devops engineer": "DevOps Engineer",
    "financial analyst": "Financial Analyst",
    "accountant": "Accountant",
    "finance manager": "Finance Manager",
    "payroll specialist": "Payroll Specialist",
    "sales executive": "Sales Executive",
    "account manager": "Account Manager",
    "sales manager": "Sales Manager",
    "business development rep": "Business Development Rep",
    "bdr": "Business Development Rep",
    "marketing coordinator": "Marketing Coordinator",
    "digital marketing specialist": "Digital Marketing Specialist",
    "content strategist": "Content Strategist",
    "marketing manager": "Marketing Manager",
    "operations analyst": "Operations Analyst",
    "supply chain coordinator": "Supply Chain Coordinator",
    "operations manager": "Operations Manager",
    "quality assurance lead": "Quality Assurance Lead",
    "qa lead": "Quality Assurance Lead",
}

ROLE_TO_DEPT: dict[str, str] = {
    role: dept for dept, roles in DEPT_ROLES.items() for role, _, _ in roles
}


def generate_raw_records(n_unique: int = 120) -> tuple[list[dict[str, Any]], dict[str, int]]:
    rng = random.Random(SEED)
    departments = list(DEPT_ROLES.keys())
    records: list[dict[str, Any]] = []
    issue_counts: dict[str, int] = {
        "missing_age": 0,
        "missing_gender": 0,
        "missing_salary": 0,
        "missing_perf_rating": 0,
        "missing_attendance": 0,
        "invalid_age": 0,
        "invalid_salary": 0,
        "invalid_perf_rating": 0,
        "invalid_attendance": 0,
        "invalid_experience": 0,
        "non_standard_dept": 0,
        "non_standard_gender": 0,
        "non_standard_attrition": 0,
        "non_standard_role": 0,
        "text_formatted_salary": 0,
        "text_formatted_attendance": 0,
        "mixed_date_format": 0,
        "whitespace_emp_id": 0,
        "duplicate_rows": 0,
    }

    start_date = date(2016, 1, 10)
    end_date = date(2025, 11, 20)
    total_days = (end_date - start_date).days

    for i in range(1, n_unique + 1):
        emp_id = f"EMP-{1000 + i}"
        dept = departments[(i - 1) % len(departments)]
        role, sal_low, sal_high = rng.choice(DEPT_ROLES[dept])

        # Realistic base values
        exp_yrs = rng.randint(1, 18)
        age = max(21, min(62, 21 + exp_yrs + rng.randint(0, 12)))
        gender = rng.choice(["Male", "Female", "Male", "Female", "Other"])
        salary = int(round(rng.randint(sal_low, sal_high) / 500.0) * 500)
        join_dt = start_date + timedelta(days=rng.randint(0, total_days))
        perf_rating = rng.choices([1, 2, 3, 4, 5], weights=[5, 12, 42, 28, 13])[0]
        attendance = round(rng.uniform(76.0, 99.5), 1)
        attrition = "Yes" if (perf_rating <= 2 and rng.random() < 0.45) or rng.random() < 0.14 else "No"

        # Inject controlled, realistic data-quality issues
        raw_emp_id: Any = emp_id
        raw_age: Any = age
        raw_gender: Any = gender
        raw_dept: Any = dept
        raw_role: Any = role
        raw_salary: Any = salary
        raw_join_date: Any = join_dt.strftime("%Y-%m-%d")
        raw_perf: Any = perf_rating
        raw_exp: Any = exp_yrs
        raw_att: Any = attendance
        raw_attr: Any = attrition
        raw_note: Any = rng.choice(["Imported_Q1", "HR_Portal", "Legacy_Sheet", None, "Verify"])

        # 1. Whitespace / casing in Employee ID
        if i in {4, 19, 44, 77, 103}:
            raw_emp_id = f"  {emp_id.lower()} "
            issue_counts["whitespace_emp_id"] += 1

        # 2. Missing values
        if i in {3, 27, 63, 98}:
            raw_age = None
            issue_counts["missing_age"] += 1
        if i in {8, 39, 71, 112}:
            raw_gender = None
            issue_counts["missing_gender"] += 1
        if i in {12, 46, 84, 109, 118}:
            raw_salary = None
            issue_counts["missing_salary"] += 1
        if i in {6, 31, 58, 92, 115}:
            raw_perf = None
            issue_counts["missing_perf_rating"] += 1
        if i in {15, 52, 88, 105}:
            raw_att = None
            issue_counts["missing_attendance"] += 1

        # 3. Invalid / out-of-range values
        if i in {17, 74}:
            raw_age = -4 if i == 17 else 145
            issue_counts["invalid_age"] += 1
        if i in {23, 81}:
            raw_salary = -52000 if i == 23 else 0
            issue_counts["invalid_salary"] += 1
        if i in {35, 95}:
            raw_perf = 6 if i == 35 else 0
            issue_counts["invalid_perf_rating"] += 1
        if i in {41, 101}:
            raw_att = 112.5 if i == 41 else -8.0
            issue_counts["invalid_attendance"] += 1
        if i in {29, 67}:
            raw_exp = -3 if i == 29 else 55
            issue_counts["invalid_experience"] += 1

        # 4. Non-standard department names
        if i % 3 == 0:
            raw_dept = rng.choice([a for a in DEPT_ALIASES[dept] if a != dept])
            issue_counts["non_standard_dept"] += 1

        # 5. Non-standard job roles (casing / typo / abbreviation)
        if i in {5, 22, 37, 51, 68, 86, 107}:
            if role == "Software Engineer":
                raw_role = "softwrae engineer"
            elif role == "System Administrator":
                raw_role = "Sys Admin"
            elif role == "Business Development Rep":
                raw_role = "bdr"
            elif role == "Quality Assurance Lead":
                raw_role = "QA Lead"
            else:
                raw_role = f" {role.lower()} "
            issue_counts["non_standard_role"] += 1

        # 6. Non-standard gender strings
        if raw_gender is not None and i % 4 == 1:
            if gender == "Male":
                raw_gender = rng.choice(["M", "male", " MALE "])
            elif gender == "Female":
                raw_gender = rng.choice(["F", "female", " f "])
            else:
                raw_gender = "other"
            issue_counts["non_standard_gender"] += 1

        # 7. Non-standard attrition values
        if i % 5 == 2:
            raw_attr = rng.choice(["Y", "yes", " YES "]) if attrition == "Yes" else rng.choice(["N", "no", " n "])
            issue_counts["non_standard_attrition"] += 1

        # 8. Wrong data types: salary stored as formatted text, age as string, attendance with '%'
        if raw_salary is not None and raw_salary > 0 and i % 6 == 0:
            raw_salary = f"${raw_salary:,}"
            issue_counts["text_formatted_salary"] += 1
        if raw_age is not None and isinstance(raw_age, int) and 18 <= raw_age <= 70 and i in {9, 33, 60, 99}:
            raw_age = str(raw_age)
        if raw_att is not None and 0 <= raw_att <= 100 and i % 7 == 0:
            raw_att = f"{raw_att}%"
            issue_counts["text_formatted_attendance"] += 1

        # 9. Mixed date formats
        if i % 4 == 0:
            raw_join_date = join_dt.strftime("%d/%m/%Y")
            issue_counts["mixed_date_format"] += 1
        elif i % 7 == 3:
            raw_join_date = join_dt.strftime("%b %d, %Y")
            issue_counts["mixed_date_format"] += 1

        records.append({
            "emp_id": raw_emp_id,
            "age_yrs": raw_age,
            "gender": raw_gender,
            "dept_name": raw_dept,
            "job_role": raw_role,
            "annual_salary": raw_salary,
            "joining_date": raw_join_date,
            "perf_rating": raw_perf,
            "experience_yrs": raw_exp,
            "attendance_pct": raw_att,
            "attrition_status": raw_attr,
            "temp_audit_note": raw_note,
        })

    # Inject 8 duplicate records (exact and near-duplicate with whitespace/casing)
    dup_indices = [2, 11, 24, 38, 55, 70, 89, 110]
    for idx in dup_indices:
        dup_row = dict(records[idx])
        if idx % 2 == 0 and isinstance(dup_row["emp_id"], str):
            dup_row["emp_id"] = dup_row["emp_id"].strip().lower() + " "
        dup_row["temp_audit_note"] = "Duplicate_Import"
        records.append(dup_row)
        issue_counts["duplicate_rows"] += 1

    # Shuffle slightly while keeping mostly ordered, or insert duplicates at realistic positions
    rng.shuffle(records)
    return records, issue_counts


def style_worksheet(ws: openpyxl.worksheet.worksheet.Worksheet, header_fill_hex: str) -> None:
    header_fill = PatternFill(start_color=header_fill_hex, end_color=header_fill_hex, fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1F2937")
    thin_side = Side(style="thin", color="D1D5DB")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"

    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    for r in range(2, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = body_font
            cell.border = border
            if r % 2 == 0:
                cell.fill = zebra_fill

    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        col_letter = get_column_letter(col_idx)
        for r in range(1, ws.max_row + 1):
            val = ws.cell(row=r, column=col_idx).value
            s = "" if val is None else str(val)
            max_len = max(max_len, len(s))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 13), 32)


def write_raw_excel(records: list[dict[str, Any]], path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "HR_Raw_Data"
    headers = list(records[0].keys())
    ws.append(headers)
    for rec in records:
        ws.append([rec[h] for h in headers])
    style_worksheet(ws, "7F1D1D")
    wb.save(path)


def parse_salary(val: Any) -> float | None:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    s = str(val).strip().replace("$", "").replace(",", "")
    if not s:
        return None
    try:
        num = float(s)
    except ValueError:
        return None
    if num <= 0 or num > 500000:
        return None
    return num


def parse_age(val: Any) -> int | None:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    try:
        num = int(float(str(val).strip()))
    except ValueError:
        return None
    if num < 18 or num > 70:
        return None
    return num


def parse_attendance(val: Any) -> float | None:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    s = str(val).strip().replace("%", "")
    try:
        num = float(s)
    except ValueError:
        return None
    if num < 0 or num > 100:
        return None
    return round(num, 1)


def parse_perf(val: Any) -> int | None:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    try:
        num = int(float(str(val).strip()))
    except ValueError:
        return None
    if num < 1 or num > 5:
        return None
    return num


def parse_experience(val: Any, age: int | None) -> int | None:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    try:
        num = int(float(str(val).strip()))
    except ValueError:
        return None
    if num < 0 or num > 45:
        return None
    if age is not None and num > (age - 18):
        return None
    return num


def parse_joining_date(val: Any) -> date | None:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%b %d, %Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def standardize_dept(val: Any) -> str:
    if val is None:
        return "Unknown"
    s = " ".join(str(val).strip().lower().split())
    mapping = {
        "hr": "Human Resources",
        "h.r.": "Human Resources",
        "human resource": "Human Resources",
        "human resources": "Human Resources",
        "it": "IT",
        "i.t.": "IT",
        "information tech": "IT",
        "info tech": "IT",
        "fin": "Finance",
        "finance": "Finance",
        "sales": "Sales",
        "sales dept": "Sales",
        "mktg": "Marketing",
        "marketing": "Marketing",
        "ops": "Operations",
        "operations": "Operations",
    }
    return mapping.get(s, s.title())


def standardize_gender(val: Any) -> str | None:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    s = str(val).strip().lower()
    if s in {"m", "male"}:
        return "Male"
    if s in {"f", "female"}:
        return "Female"
    if s in {"other", "non-binary", "nb"}:
        return "Other"
    return None


def standardize_attrition(val: Any) -> str:
    if val is None:
        return "No"
    s = str(val).strip().lower()
    if s in {"y", "yes", "1", "true"}:
        return "Yes"
    return "No"


def standardize_role(val: Any) -> str:
    if val is None:
        return "Unknown"
    s = " ".join(str(val).strip().lower().split())
    return ROLE_STANDARD_MAP.get(s, s.title())


def clean_dataset(raw_path: Path, clean_path: Path) -> dict[str, Any]:
    df_raw = pd.read_excel(raw_path, sheet_name="HR_Raw_Data", dtype=object)

    raw_stats = {
        "raw_row_count": int(len(df_raw)),
        "raw_column_count": int(len(df_raw.columns)),
        "raw_columns": list(df_raw.columns),
        "raw_null_counts": {col: int(df_raw[col].isna().sum()) for col in df_raw.columns},
        "raw_total_nulls": int(df_raw.isna().sum().sum()),
    }

    # Step 1: Drop unnecessary column
    df = df_raw.drop(columns=["temp_audit_note"]).copy()

    # Step 2: Clean & standardize Employee ID, then remove duplicates (keep first)
    df["emp_id"] = df["emp_id"].astype(str).str.strip().str.upper()
    raw_unique_ids = int(df["emp_id"].nunique())
    duplicates_removed = int(len(df) - raw_unique_ids)
    df = df.drop_duplicates(subset=["emp_id"], keep="first").copy()

    # Step 3: Standardize text columns
    df["dept_name"] = df["dept_name"].apply(standardize_dept)
    df["job_role"] = df["job_role"].apply(standardize_role)
    df["gender"] = df["gender"].apply(standardize_gender)
    df["attrition_status"] = df["attrition_status"].apply(standardize_attrition)

    # Verify/enforce department consistency based on Job Role mapping if needed
    role_dept_mismatches_fixed = 0
    for idx, row in df.iterrows():
        expected_dept = ROLE_TO_DEPT.get(row["job_role"])
        if expected_dept and row["dept_name"] != expected_dept:
            df.at[idx, "dept_name"] = expected_dept
            role_dept_mismatches_fixed += 1

    # Step 4: Parse numeric and date fields, nullifying invalid out-of-range values
    df["age_yrs"] = df["age_yrs"].apply(parse_age)
    df["annual_salary"] = df["annual_salary"].apply(parse_salary)
    df["joining_date"] = df["joining_date"].apply(parse_joining_date)
    df["perf_rating"] = df["perf_rating"].apply(parse_perf)
    df["attendance_pct"] = df["attendance_pct"].apply(parse_attendance)
    df["experience_yrs"] = [
        parse_experience(exp, age if pd.notna(age) else None)
        for exp, age in zip(df["experience_yrs"], df["age_yrs"])
    ]

    # Step 5: Impute missing/nullified values systematically (matching Power Query M logic)
    # Gender -> "Unspecified" (or Mode per dataset; let's use Mode or "Not Disclosed" - let's use Mode "Male"/"Female" or "Not Specified"; actually Mode is standard, or "Not Disclosed". Let's check: in Power Query replacing null with Mode or "Not Specified" is super clear! Let's use "Not Disclosed" or Mode - actually "Not Disclosed" avoids biasing gender distribution!).
    gender_mode = df["gender"].mode()[0]
    df["gender"] = df["gender"].fillna("Not Disclosed")

    # Age -> Median Age
    median_age = int(round(df["age_yrs"].median()))
    df["age_yrs"] = df["age_yrs"].fillna(median_age).astype(int)

    # Experience -> Median Experience capped at (Age - 18)
    median_exp = int(round(df["experience_yrs"].median()))
    df["experience_yrs"] = [
        int(min(median_exp, max(0, age - 18))) if pd.isna(exp) else int(exp)
        for exp, age in zip(df["experience_yrs"], df["age_yrs"])
    ]

    # Salary -> Department Median Salary (fallback overall median)
    dept_median_salary = df.groupby("dept_name")["annual_salary"].transform("median")
    overall_median_salary = float(df["annual_salary"].median())
    df["annual_salary"] = df["annual_salary"].fillna(dept_median_salary).fillna(overall_median_salary).round(0).astype(int)

    # Performance Rating -> Median Performance Rating
    median_perf = int(round(df["perf_rating"].median()))
    df["perf_rating"] = df["perf_rating"].fillna(median_perf).astype(int)

    # Attendance -> Mean Attendance rounded to 1 decimal
    mean_att = round(float(df["attendance_pct"].mean()), 1)
    df["attendance_pct"] = df["attendance_pct"].fillna(mean_att).round(1)

    # Step 6: Rename columns cleanly
    rename_map = {
        "emp_id": "Employee ID",
        "age_yrs": "Age",
        "gender": "Gender",
        "dept_name": "Department",
        "job_role": "Job Role",
        "annual_salary": "Salary (USD)",
        "joining_date": "Joining Date",
        "perf_rating": "Performance Rating",
        "experience_yrs": "Experience (Years)",
        "attendance_pct": "Attendance (%)",
        "attrition_status": "Attrition Status",
    }
    df = df.rename(columns=rename_map)

    # Sort cleanly by Employee ID
    df = df.sort_values("Employee ID").reset_index(drop=True)

    # Write cleaned Excel workbook with 2 sheets: HR_Cleaned_Data and Summary_Statistics
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "HR_Cleaned_Data"

    headers = list(df.columns)
    ws.append(headers)
    for _, row in df.iterrows():
        ws.append([row[h] for h in headers])

    style_worksheet(ws, "1E3A8A")

    # Apply explicit Excel number/date formatting on cleaned sheet
    col_idx_map = {h: idx + 1 for idx, h in enumerate(headers)}
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=col_idx_map["Age"]).number_format = "0"
        ws.cell(row=r, column=col_idx_map["Salary (USD)"]).number_format = "$#,##0"
        ws.cell(row=r, column=col_idx_map["Joining Date"]).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=col_idx_map["Performance Rating"]).number_format = "0"
        ws.cell(row=r, column=col_idx_map["Experience (Years)"]).number_format = "0"
        ws.cell(row=r, column=col_idx_map["Attendance (%)"]).number_format = "0.0"

    # Add Summary_Statistics sheet
    ws_sum = wb.create_sheet("Summary_Statistics")
    ws_sum.append(["Metric", "Value"])
    summary_rows = [
        ("Total Clean Employee Records", int(len(df))),
        ("Unique Employee IDs", int(df["Employee ID"].nunique())),
        ("Remaining Missing Values", int(df.isna().sum().sum())),
        ("Average Age (Years)", round(float(df["Age"].mean()), 2)),
        ("Min / Max Age", f"{int(df['Age'].min())} / {int(df['Age'].max())}"),
        ("Average Salary (USD)", round(float(df["Salary (USD)"].mean()), 2)),
        ("Median Salary (USD)", round(float(df["Salary (USD)"].median()), 2)),
        ("Min / Max Salary (USD)", f"${int(df['Salary (USD)'].min()):,} / ${int(df['Salary (USD)'].max()):,}"),
        ("Average Experience (Years)", round(float(df["Experience (Years)"].mean()), 2)),
        ("Average Attendance (%)", round(float(df["Attendance (%)"].mean()), 2)),
        ("Average Performance Rating", round(float(df["Performance Rating"].mean()), 2)),
        ("Attrition Rate (%)", round(float((df["Attrition Status"] == "Yes").mean() * 100), 2)),
    ]
    for m, v in summary_rows:
        ws_sum.append([m, v])

    ws_sum.append([])
    ws_sum.append(["Department", "Employee Count", "Avg Salary (USD)", "Avg Attendance (%)", "Attrition Count"])
    dept_group = df.groupby("Department").agg(
        count=("Employee ID", "count"),
        avg_sal=("Salary (USD)", "mean"),
        avg_att=("Attendance (%)", "mean"),
        attr_cnt=("Attrition Status", lambda s: int((s == "Yes").sum())),
    ).reset_index()
    for _, drow in dept_group.iterrows():
        ws_sum.append([
            drow["Department"],
            int(drow["count"]),
            round(float(drow["avg_sal"]), 2),
            round(float(drow["avg_att"]), 2),
            int(drow["attr_cnt"]),
        ])
    style_worksheet(ws_sum, "0F766E")
    wb.save(clean_path)

    # Validation checks
    validation = {
        "remaining_nulls_total": int(df.isna().sum().sum()),
        "unique_employee_ids": int(df["Employee ID"].nunique()),
        "total_clean_rows": int(len(df)),
        "all_ids_unique": bool(df["Employee ID"].is_unique),
        "age_min": int(df["Age"].min()),
        "age_max": int(df["Age"].max()),
        "age_valid_18_70": bool((df["Age"].between(18, 70)).all()),
        "salary_min": int(df["Salary (USD)"].min()),
        "salary_max": int(df["Salary (USD)"].max()),
        "salary_positive": bool((df["Salary (USD)"] > 0).all()),
        "perf_min": int(df["Performance Rating"].min()),
        "perf_max": int(df["Performance Rating"].max()),
        "perf_valid_1_5": bool((df["Performance Rating"].between(1, 5)).all()),
        "att_min": float(df["Attendance (%)"].min()),
        "att_max": float(df["Attendance (%)"].max()),
        "att_valid_0_100": bool((df["Attendance (%)"].between(0, 100)).all()),
        "exp_min": int(df["Experience (Years)"].min()),
        "exp_max": int(df["Experience (Years)"].max()),
        "exp_consistent_with_age": bool((df["Experience (Years)"] <= df["Age"] - 18).all()),
        "all_dates_valid": bool(all(isinstance(d, date) for d in df["Joining Date"])),
        "date_min": str(min(df["Joining Date"])),
        "date_max": str(max(df["Joining Date"])),
        "departments_standardized": sorted(df["Department"].unique().tolist()),
        "genders_standardized": sorted(df["Gender"].unique().tolist()),
        "attrition_standardized": sorted(df["Attrition Status"].unique().tolist()),
        "role_dept_consistent": bool(
            all(ROLE_TO_DEPT.get(r) == d for r, d in zip(df["Job Role"], df["Department"]))
        ),
        "duplicates_removed": duplicates_removed,
        "role_dept_mismatches_fixed": role_dept_mismatches_fixed,
        "imputation_values": {
            "median_age": median_age,
            "median_experience": median_exp,
            "overall_median_salary": overall_median_salary,
            "median_perf_rating": median_perf,
            "mean_attendance": mean_att,
            "gender_fallback": "Not Disclosed",
            "gender_observed_mode": str(gender_mode),
        },
        "department_breakdown": dept_group.to_dict(orient="records"),
        "summary_metrics": {m: v for m, v in summary_rows},
    }

    return {"raw": raw_stats, "validation": validation}


def main() -> None:
    BASE_DIR.mkdir(parents=True, exist_ok=True)
    records, issue_counts = generate_raw_records(120)
    write_raw_excel(records, RAW_XLSX)
    result = clean_dataset(RAW_XLSX, CLEAN_XLSX)
    result["injected_issues"] = issue_counts

    with open(SUMMARY_JSON, "w", encoding="utf-8") as f:
        json.dump(result, f, indent=2)

    print("Generated:", RAW_XLSX)
    print("Generated:", CLEAN_XLSX)
    print("Generated:", SUMMARY_JSON)
    print(json.dumps(result, indent=2))


if __name__ == "__main__":
    main()
