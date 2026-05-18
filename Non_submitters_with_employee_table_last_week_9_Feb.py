# Python 3.10+
# Author: Florian Demir (Sustainability Data Analyst)
# Purpose: Find employees (ONLY from predefined SITES list) who did NOT submit forms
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
# WHITELISTED SITES & EMPLOYEES
# ==============================
SITES = {
    "Kvandal": [
        (1,"Kai Rune Baustad","CMT"),
        (2,"Wiktor Macek","CMT"),
        (3,"Patrick Walsh","CMT"),
        (4,"Etienne Boeracker","CMT"),
        (5,"Ole Kistrup Vilnes","CMT"),
        (7,"Rouzbeh Tiatichad","HSE officer"),
        (8,"Carlos Fernandes","HSE officer"),
    ],
    "Viana do Castelo": [
        (1,"Tony Carrie","CMT"),
        (2,"Joao Lopes","CMT"),
        (3,"Frits van der Vlies","CMT"),
        (4,"Rafael Ramos","HSE officer"),
    ],
    "Pegasus": [
        (1,"Amirmasoud Shahri","CMT"),
        (2,"Sara Ingersol","CMT"),
        (3,"Abdul Rahman Nawabi","CMT"),
        (4,"Thommas Alfredsen Eliassen","CMT"),
        (5,"Angelique Carron","CMT"),
        (7,"Bård Jortveit","CMT"),
        (8,"Bjørn Arvid Karlsen","CMT"),
        (9,"Carlos Braga","CMT"),
        (10,"Christian Rogstad","CMT"),
        (11,"Gareth McMahon","CMT"),
        (12,"Gilles Torbeyns","CMT"),
        (13,"Grzegorz Kempa","CMT"),
        (14,"Hans Aas","CMT"),
        (15,"Inge Dahl","CMT"),
        (16,"Liam O`Rourke","CMT"),
        (17,"Magdalena Imiolek-Obrys","CMT"),
        (18,"Reynaldo Tenio","CMT"),
        (19,"Rohit Jathar","CMT"),
        (20,"Stian Askbo","CMT"),
        (21,"Victor Vella","CMT"),
        (22,"Tommy Bolarinwa","CMT"),
        (23,"Eirik Karlsen","HSE officer"),
        (24,"Tommy Slåen","HSE officer"),
        (25,"Stine Olsen Lund","HSE officer"),
        (26,"Marte Carron","Site HSE Admin"),
        (27,"Daniel Hegedus","HSE lead"),
        (28,"Karol Pastucha","HSE officer"),
        (29,"Carlos Ribeiro","HSE officer"),
        (30,"David Sousa","HSE officer"),
        (31,"Sergio Torres","HSE officer"),
    ],
    "FIN04": [
        (1,"Mansoor Ardam","CMT"),
        (2,"Farman Nasiri","CMT"),
        (3,"Pauli Majakero","CMT"),
        (4,"Sigrid Holohan","CMT"),
        (5,"Janne Kurikka","CMT"),
        (6,"Alireza Assadi","CMT"),
        (7,"Andrei Shkarichev","CMT"),
        (8,"Yossef Krausz","CMT"),
        (9,"Jari Levänen","CMT"),
        (10,"Richard Stetz","CMT"),
        (11,"Pavel Tereshin","CMT"),
        (12,"Juha Ylihärsilä","CMT"),
        (13,"Ville Moisio","CMT"),
        (14,"Jaanus Sarapik","HSE lead"),
        (15,"Cristian Casian","HSE officer"),
        (16,"Diego Nunes","HSE officer"),
        (17,"Alexandru-Marian Stan","HSE officer"),
    ],
    "Vantaa": [
        (1,"Pekka Sallinen","CMT"),
        (2,"Järno Gronlund","CMT"),
        (3,"Timo Rantanen","CMT"),
        (4,"José Maria Santos-Silva","CMT"),
        (5,"Harri Pikkarainen","CMT"),
        (6,"Mikko Makinen-Malmberg","CMT"),
        (7,"Magomed Dzjumajev","CMT"),
        (8,"Janne Vetaja","CMT"),
        (9,"Tiberiu Rotea","CMT"),
        (10,"Ruslan Nevinnyi","CMT"),
        (11,"Joonas Koskinen","CMT"),
        (12,"Marjan Kiani","HSE officer"),
        (13,"Tommi Kuusisto","Site HSE Admin"),
        (14,"Liliia Pennanen","HSE officer"),
        (15,"Nicklas Bengtsson","HSE officer"),
        (16,"Sofia Goncalves","HSE lead"),
        (17,"Pedro Almeida","HSE officer"),
        (18,"Sebastian Perez","HSE officer"),
        (19,"Dominika Paulenova","HSE officer"),
        (20,"Risto Puronen","HSE officer"),
        (21,"Ana Damiao","CMT"),
        (22,"Pedro Terrinca","CMT"),
        (23,"Haakan Aasheim","CMT"),
    ],
    "Conapto": [
        (1,"Bogesh Narayana",""),
        (2,"Mattias Tejne",""),
        (3,"Philip Awad",""),
        (4,"Anders Ekman",""),
        (5,"Kiran Basavanna",""),
        (6,"Fana Ebuy Abrha",""),
        (7,"Claes Lindelof",""),
        (8,"Henrik Falkenstrand",""),
        (9,"Andreas Karlsson",""),
        (10,"Fredrik Attack",""),
        (11,"Peter Boderus",""),
        (12,"Robert Ortegren",""),
        (13,"Amin Behzadirad",""),
        (14,"Adrian Enderborg",""),
        (15,"Rose Oparaocha",""),
        (16,"Toblas Marklund",""),
        (17,"Erik Berglund",""),
        (18,"Immanuel Moses",""),
        (19,"Tiago Matos Pereira",""),
        (20,"Victor Emanuel Marcalo Mesquta",""),
        (21,"Iliana Kargakou",""),
    ],
}

# ==============================
# BUILD WHITELIST MAPS
# ==============================
employee_site_map = {}
whitelisted_employees = set()

for site, people in SITES.items():
    for _, name, _ in people:
        clean_name = name.strip()
        employee_site_map[clean_name] = site
        whitelisted_employees.add(clean_name)

# ==============================
# LOAD KPI DATA
# ==============================
kpi_df = pd.read_excel(performance_kpi_path)
kpi_df.columns = kpi_df.columns.str.strip()

kpi_df["Form date"] = pd.to_datetime(
    kpi_df["Form date"],
    errors="coerce",
    dayfirst=True
)

kpi_df["Created by (Proper)"] = (
    kpi_df["Created by (Proper)"]
    .astype(str)
    .str.strip()
)

# ==============================
# PREVIOUS ISO WEEK (Power BI aligned)
# ==============================
today = datetime.today()

current_iso_anchor = today - timedelta(days=today.weekday()) + timedelta(days=3)
previous_iso_anchor = current_iso_anchor - timedelta(days=7)

iso = previous_iso_anchor.isocalendar()
previous_iso_yearweek = f"{iso.year}-W{iso.week:02d}"

# ==============================
# ISO YEAR-WEEK COLUMN
# ==============================
def iso_yearweek_from_date(d):
    if pd.isna(d):
        return None
    anchor = d - timedelta(days=d.weekday()) + timedelta(days=3)
    iso = anchor.isocalendar()
    return f"{iso.year}-W{iso.week:02d}"

kpi_df["ISO_YearWeek"] = kpi_df["Form date"].apply(iso_yearweek_from_date)

# ==============================
# FILTER PREVIOUS WEEK + WHITELIST
# ==============================
kpi_previous_week = kpi_df[
    (kpi_df["ISO_YearWeek"] == previous_iso_yearweek) &
    (kpi_df["Created by (Proper)"].isin(whitelisted_employees))
]

submitted_people = set(kpi_previous_week["Created by (Proper)"].unique())

# ==============================
# LAST SUBMISSION DATE (WHITELIST ONLY)
# ==============================
last_submission_map = (
    kpi_df[kpi_df["Created by (Proper)"].isin(whitelisted_employees)]
    .dropna(subset=["Form date"])
    .groupby("Created by (Proper)")["Form date"]
    .max()
    .to_dict()
)

# ==============================
# FIND NON-SUBMITTERS
# ==============================
not_submitted = sorted(whitelisted_employees - submitted_people)

# ==============================
# OUTPUT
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
    "Checked_Week": previous_iso_yearweek,
    "Check_Date": today.strftime("%Y-%m-%d")
})

# ==============================
# SAVE FILE
# ==============================
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
output_dir = os.path.dirname(performance_kpi_path)

output_path = os.path.join(
    output_dir,
    f"Missing_Submissions_{previous_iso_yearweek}_{timestamp}.xlsx"
)

output_df.to_excel(output_path, index=False)

print("Check completed successfully")
print(f"ISO Week checked: {previous_iso_yearweek}")
print(f"Missing submissions file created: {output_path}")
