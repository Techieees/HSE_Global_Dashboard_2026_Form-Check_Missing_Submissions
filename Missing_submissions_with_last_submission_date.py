# This code has been written by Florian Demir (Sustainability Data Analyst)

import pandas as pd
import os
from datetime import datetime, timedelta

# ==============================
# FILE PATHS
# ==============================
performance_kpi_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\Performance KPI.xlsx"
form_check_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\Form check\Form_Check.xlsx"

# ==============================
# SETTINGS
# ==============================
WEEKS_TO_CHECK = 1   # 1 = last week only, 3 = last 3 weeks

# ==============================
# LOAD DATA
# ==============================
kpi_df = pd.read_excel(performance_kpi_path)
form_df = pd.read_excel(form_check_path)

# Normalize column names
kpi_df.columns = kpi_df.columns.str.strip()
form_df.columns = form_df.columns.str.strip()

# ==============================
# PREPARE KPI DATA
# ==============================
kpi_df['Form date'] = pd.to_datetime(kpi_df['Form date'], errors='coerce')

# ISO Year-Week
kpi_df['ISO_YearWeek'] = kpi_df['Form date'].dt.strftime('%G-W%V')

# Calculate valid weeks
today = datetime.today()
valid_weeks = [
    (today - timedelta(weeks=i)).strftime('%G-W%V')
    for i in range(1, WEEKS_TO_CHECK + 1)
]

# Filter only last X weeks
kpi_recent = kpi_df[
    kpi_df['ISO_YearWeek'].isin(valid_weeks)
]

# People who submitted in last X weeks
submitted_people = set(
    kpi_recent['Created by (Proper)'].dropna().str.strip().unique()
)

# Butun modelleri deneyelim bu sonucu yine begenmedim bir yerden sonra butun degerler ayni oluyor. Butun forecasting yontemlerini deneyelim lutfen duzgun bir forecasting yapmak istiyorum. Istatiksek olarak da anlamli olmali. Ayrica Modellerin tam ismini yaz model sutununa kisaltmalarini degil tam isimleri lazim.



# ==============================
# LAST SUBMISSION DATE (ALL TIME)
# ==============================
last_submission_map = (
    kpi_df
    .dropna(subset=['Created by (Proper)'])
    .assign(CreatedBy=lambda x: x['Created by (Proper)'].str.strip())
    .groupby('CreatedBy')['Form date']
    .max()
    .to_dict()
)

# ==============================
# PREPARE FORM CHECK DATA
# ==============================
expected_people = set(
    form_df['EmployeeName'].dropna().str.strip().unique()
)

# ==============================
# FIND NON-SUBMITTERS
# ==============================
not_submitted = sorted(expected_people - submitted_people)

# ==============================
# OUTPUT DATAFRAME
# ==============================
output_df = pd.DataFrame({
    'EmployeeName': not_submitted,
    'Last_Submission_Date': [
        last_submission_map.get(name) for name in not_submitted
    ],
    'Checked_Weeks': ', '.join(valid_weeks),
    'Check_Date': today.strftime('%Y-%m-%d')
})

# ==============================
# SAVE OUTPUT
# ==============================
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
output_dir = os.path.dirname(performance_kpi_path)
output_path = os.path.join(
    output_dir,
    f"Missing_Submissions_{timestamp}.xlsx"
)

output_df.to_excel(output_path, index=False)

print("Check completed successfully")
print(f"Missing submissions file created: {output_path}")
