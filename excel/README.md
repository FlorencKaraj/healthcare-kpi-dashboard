# Excel dashboard

The workbook `healthcare_kpi_dashboard.xlsx` is generated reproducibly by
`scripts/generate_data_and_dashboard.py` (openpyxl), so the dashboard always
matches the SQL outputs in `outputs/`.

Sheets in the workbook:

- **Dashboard** — KPI tiles (admissions, average length of stay, average
  treatment cost, readmission rate), KPI table by department and a bar chart
  of admissions by department. Print-ready landscape A4.
- **Monthly trend** — monthly KPI table with a line chart of admissions.
- **Kpi By Age Group** — admissions, stay, cost and readmission by age group.
- **Readmission Drivers** — readmission rate by department and age segment.
- **Data** — the full synthetic dataset with filters.
- **README** — purpose, data note and author.

Generate it with:

```bash
pip install openpyxl
python scripts/generate_data_and_dashboard.py
```
