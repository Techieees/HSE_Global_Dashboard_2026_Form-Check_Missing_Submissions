# Python 3.10+
# Author: Florian Demir (Sustainability Data Analyst)
# Purpose: Find employees who did NOT submit forms in the CURRENT ISO week
# ISO logic aligned 1:1 with Power BI DateTable (ISO anchor = Thursday)

import pandas as pd
import os
from datetime import datetime, timedelta

# ==============================
# FILE PATHS
# ==============================
performance_kpi_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\Performance KPI.xlsx"
form_check_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\Form check\Form_Check.xlsx"

# ==============================
# LOAD DATA
# ==============================
kpi_df = pd.read_excel(performance_kpi_path)
form_df = pd.read_excel(form_check_path)

# Normalize column names
kpi_df.columns = kpi_df.columns.str.strip()
form_df.columns = form_df.columns.str.strip()

# ==============================
# DATE PREPARATION
# ==============================
kpi_df["Form date"] = pd.to_datetime(
    kpi_df["Form date"],
    errors="coerce",
    dayfirst=True
)

# ==============================
# NAME NORMALIZATION (CRITICAL)
# ==============================
def normalize_name(s):
    if pd.isna(s):
        return None
    return (
        str(s)
        .strip()
        .lower()
        .replace("  ", " ")
    )

kpi_df["CreatedBy_norm"] = kpi_df["Created by (Proper)"].apply(normalize_name)
form_df["EmployeeName_norm"] = form_df["EmployeeName"].apply(normalize_name)

# ==============================
# CURRENT ISO WEEK (Power BI aligned)
# ==============================
today = datetime.today()

iso_anchor = today - timedelta(days=today.weekday()) + timedelta(days=3)
current_iso_year = iso_anchor.isocalendar().year
current_iso_week = iso_anchor.isocalendar().week
current_iso_yearweek = f"{current_iso_year}-W{current_iso_week:02d}"

# ==============================
# ADD ISO YEAR-WEEK TO KPI DATA
# ==============================
def iso_yearweek_from_date(d):
    if pd.isna(d):
        return None
    anchor = d - timedelta(days=d.weekday()) + timedelta(days=3)
    iso = anchor.isocalendar()
    return f"{iso.year}-W{iso.week:02d}"

kpi_df["ISO_YearWeek"] = kpi_df["Form date"].apply(iso_yearweek_from_date)

# ==============================
# FILTER CURRENT ISO WEEK
# ==============================
kpi_current_week = kpi_df[
    kpi_df["ISO_YearWeek"] == current_iso_yearweek
]

submitted_people = set(
    kpi_current_week["CreatedBy_norm"]
    .dropna()
    .unique()
)

# ==============================
# LAST SUBMISSION DATE (ALL TIME)
# ==============================
last_submission_map = (
    kpi_df
    .dropna(subset=["CreatedBy_norm", "Form date"])
    .groupby("CreatedBy_norm")["Form date"]
    .max()
    .to_dict()
)

# ==============================
# PREPARE FORM CHECK (EMPLOYEE + SITE)
# ==============================
site_col = None
for c in form_df.columns:
    if c.lower() in ["site", "sitename"]:
        site_col = c
        break

if site_col is None:
    raise ValueError("Site column not found in Form_Check file")

form_df[site_col] = form_df[site_col].astype(str).str.strip()

employee_site_map = (
    form_df
    .dropna(subset=["EmployeeName_norm"])
    .set_index("EmployeeName_norm")[site_col]
    .to_dict()
)

expected_people = set(employee_site_map.keys())

# ==============================
# FIND NON-SUBMITTERS
# ==============================
not_submitted = sorted(expected_people - submitted_people)

# ==============================
# OUTPUT DATAFRAME
# ==============================
output_df = pd.DataFrame({
    "EmployeeName": not_submitted,
    "Site": [employee_site_map.get(name) for name in not_submitted],
    "Last_Submission_Date": [
        last_submission_map.get(name).strftime("%Y-%m-%d")
        if last_submission_map.get(name) is not None
        else None
        for name in not_submitted
    ],
    "Checked_Week": current_iso_yearweek,
    "Check_Date": today.strftime("%Y-%m-%d")
})

# ==============================
# SAVE OUTPUT
# ==============================
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
output_dir = os.path.dirname(performance_kpi_path)

output_path = os.path.join(
    output_dir,
    f"Missing_Submissions_{current_iso_yearweek}_{timestamp}.xlsx"
)

output_df.to_excel(output_path, index=False)

print("Check completed successfully")
print(f"ISO Week checked: {current_iso_yearweek}")
print(f"Missing submissions file created: {output_path}")
