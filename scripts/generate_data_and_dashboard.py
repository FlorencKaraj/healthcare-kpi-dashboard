import csv, random, sqlite3, statistics
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

BASE = Path(__file__).resolve().parents[1]
random.seed(42)
departments = {
    "Cardiology": (6.5, 5200, 0.14),
    "Orthopedics": (5.2, 6100, 0.08),
    "Internal Medicine": (7.8, 4300, 0.16),
    "Neurology": (8.4, 6800, 0.15),
    "Geriatrics": (11.5, 3900, 0.21),
    "General Surgery": (5.8, 5700, 0.10),
}
rows=[]
start=date(2025,1,1)
for i in range(1,1201):
    dept=random.choices(list(departments), weights=[18,17,22,13,16,14])[0]
    mean_los, mean_cost, readm_p = departments[dept]
    age=int(min(96,max(18,random.gauss(64,17))))
    admission=start+timedelta(days=random.randint(0,364))
    los=max(1,int(round(random.gauss(mean_los + max(0,age-70)*0.08, 2.6))))
    discharge=admission+timedelta(days=los)
    cost=round(max(650, random.gauss(mean_cost + los*260 + max(0,age-75)*45, 1450)),2)
    readmitted=1 if random.random() < readm_p + (0.05 if age>=80 else 0) else 0
    rows.append({
        "patient_id": f"P{i:04d}", "age": age,
        "gender": random.choice(["Female","Male"]),
        "department": dept,
        "admission_date": admission.isoformat(),
        "discharge_date": discharge.isoformat(),
        "length_of_stay_days": los,
        "treatment_cost_eur": cost,
        "readmitted_30d": readmitted,
    })
rows.sort(key=lambda r:r["admission_date"])
for d in ["data","sql","outputs","excel","scripts"]:
    (BASE/d).mkdir(parents=True, exist_ok=True)
with open(BASE/"data/healthcare_kpi_data.csv","w",newline="") as f:
    w=csv.DictWriter(f,fieldnames=rows[0].keys()); w.writeheader(); w.writerows(rows)

con=sqlite3.connect(":memory:")
con.execute("""CREATE TABLE admissions (
 patient_id TEXT PRIMARY KEY, age INTEGER, gender TEXT, department TEXT,
 admission_date TEXT, discharge_date TEXT, length_of_stay_days INTEGER,
 treatment_cost_eur REAL, readmitted_30d INTEGER)""")
con.executemany("INSERT INTO admissions VALUES (?,?,?,?,?,?,?,?,?)", [tuple(r.values()) for r in rows])

queries = {
"kpi_overview": """SELECT COUNT(*) AS admissions,
 ROUND(AVG(length_of_stay_days),2) AS avg_length_of_stay_days,
 ROUND(AVG(treatment_cost_eur),2) AS avg_treatment_cost_eur,
 ROUND(SUM(treatment_cost_eur),2) AS total_treatment_cost_eur,
 ROUND(100.0*AVG(readmitted_30d),2) AS readmission_rate_pct,
 ROUND(AVG(treatment_cost_eur/NULLIF(length_of_stay_days,0)),2) AS avg_cost_per_day_eur
FROM admissions;""",
"kpi_by_department": """SELECT department, COUNT(*) AS admissions,
 ROUND(AVG(age),1) AS avg_age,
 ROUND(AVG(length_of_stay_days),2) AS avg_length_of_stay_days,
 ROUND(AVG(treatment_cost_eur),2) AS avg_treatment_cost_eur,
 ROUND(SUM(treatment_cost_eur),2) AS total_treatment_cost_eur,
 ROUND(100.0*AVG(readmitted_30d),2) AS readmission_rate_pct
FROM admissions GROUP BY department ORDER BY admissions DESC;""",
"monthly_trend": """SELECT substr(admission_date,1,7) AS admission_month, COUNT(*) AS admissions,
 ROUND(AVG(length_of_stay_days),2) AS avg_length_of_stay_days,
 ROUND(AVG(treatment_cost_eur),2) AS avg_treatment_cost_eur,
 ROUND(100.0*AVG(readmitted_30d),2) AS readmission_rate_pct
FROM admissions GROUP BY admission_month ORDER BY admission_month;""",
"kpi_by_age_group": """SELECT CASE WHEN age<40 THEN '18-39' WHEN age<60 THEN '40-59'
 WHEN age<75 THEN '60-74' ELSE '75+' END AS age_group,
 COUNT(*) AS admissions,
 ROUND(AVG(length_of_stay_days),2) AS avg_length_of_stay_days,
 ROUND(AVG(treatment_cost_eur),2) AS avg_treatment_cost_eur,
 ROUND(100.0*AVG(readmitted_30d),2) AS readmission_rate_pct
FROM admissions GROUP BY age_group ORDER BY MIN(age);""",
"readmission_drivers": """SELECT department,
 CASE WHEN age>=75 THEN '75+' ELSE 'Under 75' END AS age_segment,
 COUNT(*) AS admissions,
 ROUND(100.0*AVG(readmitted_30d),2) AS readmission_rate_pct,
 ROUND(AVG(length_of_stay_days),2) AS avg_length_of_stay_days
FROM admissions GROUP BY department, age_segment
ORDER BY readmission_rate_pct DESC;""",
}
results={}
for name,q in queries.items():
    cur=con.execute(q); cols=[d[0] for d in cur.description]; data=cur.fetchall(); results[name]=(cols,data)
    with open(BASE/f"outputs/{name}.csv","w",newline="") as f:
        w=csv.writer(f); w.writerow(cols); w.writerows(data)

(BASE/"sql/schema.sql").write_text("""-- Healthcare KPI Dashboard: table definition (SQLite / standard SQL)
CREATE TABLE admissions (
    patient_id          TEXT PRIMARY KEY,
    age                 INTEGER,
    gender              TEXT,
    department          TEXT,
    admission_date      DATE,
    discharge_date      DATE,
    length_of_stay_days INTEGER,
    treatment_cost_eur  REAL,
    readmitted_30d      INTEGER  -- 1 = readmitted within 30 days, 0 = not readmitted
);
""")
sql_text="-- Healthcare KPI Dashboard: KPI queries\n-- Each query is also saved as a CSV in outputs/ and visualised in the Excel dashboard.\n\n"
for name,q in queries.items():
    sql_text += f"-- {name}\n{q}\n\n"
(BASE/"sql/kpi_queries.sql").write_text(sql_text)

# Excel dashboard
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter
wb=Workbook()
navy="0F3556"; teal="0E7C7B"; light="EAF3F3"; amber="E9A23B"; white="FFFFFF"
thin=Side(style="thin",color="D9E2E2"); border=Border(left=thin,right=thin,top=thin,bottom=thin)
def style_header(ws,row,cols,fill=navy):
    for c in range(1,cols+1):
        cell=ws.cell(row=row,column=c); cell.font=Font(name="Calibri",bold=True,color=white,size=11)
        cell.fill=PatternFill("solid",fgColor=fill); cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); cell.border=border
def add_table(ws,title,cols,data,start_row=1):
    ws.cell(row=start_row,column=1,value=title).font=Font(name="Calibri",bold=True,size=14,color=navy)
    for j,h in enumerate(cols,1): ws.cell(row=start_row+1,column=j,value=h)
    style_header(ws,start_row+1,len(cols))
    for i,row in enumerate(data,start_row+2):
        for j,v in enumerate(row,1):
            cell=ws.cell(row=i,column=j,value=v); cell.font=Font(name="Calibri",size=11); cell.border=border
            cell.alignment=Alignment(horizontal="left" if j==1 else "center")
            if i%2==0: cell.fill=PatternFill("solid",fgColor=light)
    for j,h in enumerate(cols,1): ws.column_dimensions[get_column_letter(j)].width=max(16,min(30,len(str(h))+4))
    return start_row+1

ws=wb.active; ws.title="Dashboard"; ws.sheet_properties.pageSetUpPr.fitToPage=True
ws.page_setup.orientation="landscape"; ws.page_setup.paperSize=ws.PAPERSIZE_A4; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=1
ws.merge_cells("A1:H1"); c=ws["A1"]; c.value="Healthcare KPI Dashboard"; c.font=Font(name="Calibri",bold=True,size=20,color=white); c.fill=PatternFill("solid",fgColor=navy); c.alignment=Alignment(vertical="center")
ws.row_dimensions[1].height=34
ws.merge_cells("A2:H2"); c=ws["A2"]; c.value="Synthetic admissions data 2025 · SQL KPIs visualised in Excel · Florenc Karaj"; c.font=Font(name="Calibri",italic=True,size=11,color=navy); c.fill=PatternFill("solid",fgColor=light)
ov=dict(zip(results["kpi_overview"][0],results["kpi_overview"][1][0]))
tiles=[("Admissions",ov["admissions"],"#,##0"),("Avg. length of stay",ov["avg_length_of_stay_days"],'0.00" days"'),
("Avg. treatment cost",ov["avg_treatment_cost_eur"],'€#,##0'),("Readmission rate",ov["readmission_rate_pct"]/100,"0.00%")]
for i,(label,val,fmt) in enumerate(tiles):
    col=1+i*2; ws.merge_cells(start_row=4,start_column=col,end_row=4,end_column=col+1); ws.merge_cells(start_row=5,start_column=col,end_row=5,end_column=col+1)
    a=ws.cell(row=4,column=col,value=label); a.font=Font(name="Calibri",bold=True,size=11,color=white); a.fill=PatternFill("solid",fgColor=teal); a.alignment=Alignment(horizontal="center")
    b=ws.cell(row=5,column=col,value=val); b.number_format=fmt; b.font=Font(name="Calibri",bold=True,size=18,color=navy); b.fill=PatternFill("solid",fgColor=light); b.alignment=Alignment(horizontal="center")
for col,w in zip("ABCDEFGH",[18,18,18,18,18,18,18,18]): ws.column_dimensions[col].width=w
dept_cols,dept_data=results["kpi_by_department"]
hdr=add_table(ws,"KPIs by department",dept_cols,dept_data,start_row=7)
for col in "ABCDEFGH": ws.column_dimensions[col].width=18
chart=BarChart(); chart.type="col"; chart.title="Admissions by department"; chart.y_axis.title="Admissions"; chart.x_axis.title="Department"; chart.legend=None
chart.add_data(Reference(ws,min_col=2,min_row=hdr,max_row=hdr+len(dept_data)),titles_from_data=True)
chart.set_categories(Reference(ws,min_col=1,min_row=hdr+1,max_row=hdr+len(dept_data))); chart.height=7; chart.width=14
ws.add_chart(chart,"A16")
mon_cols,mon_data=results["monthly_trend"]
ws2=wb.create_sheet("Monthly trend"); hdr2=add_table(ws2,"Monthly trend",mon_cols,mon_data)
lc=LineChart(); lc.title="Admissions by month"; lc.y_axis.title="Admissions"; lc.legend=None
lc.add_data(Reference(ws2,min_col=2,min_row=hdr2,max_row=hdr2+len(mon_data)),titles_from_data=True)
lc.set_categories(Reference(ws2,min_col=1,min_row=hdr2+1,max_row=hdr2+len(mon_data))); lc.height=7; lc.width=15; ws2.add_chart(lc,"A16")
for name in ["kpi_by_age_group","readmission_drivers"]:
    cols,data=results[name]; s=wb.create_sheet(name.replace("_"," ").title()[:31]); add_table(s,name.replace("_"," ").title(),cols,data)
ws3=wb.create_sheet("Data")
cols=list(rows[0].keys())
for j,h in enumerate(cols,1): ws3.cell(row=1,column=j,value=h)
style_header(ws3,1,len(cols))
for i,r in enumerate(rows,2):
    for j,h in enumerate(cols,1): ws3.cell(row=i,column=j,value=r[h])
ws3.freeze_panes="A2"; ws3.auto_filter.ref=ws3.dimensions
for j,h in enumerate(cols,1): ws3.column_dimensions[get_column_letter(j)].width=max(14,len(h)+2)
ws4=wb.create_sheet("README")
notes=[("Healthcare KPI Dashboard",""),("Purpose","SQL + Excel KPI reporting for hospital admissions: volume, length of stay, treatment cost and 30-day readmissions."),
("Data","Synthetic dataset generated for portfolio purposes (1,200 admissions, 2025). No real patient data."),
("SQL","See sql/schema.sql and sql/kpi_queries.sql in the GitHub repository. Query outputs are saved in outputs/."),
("Excel","Dashboard sheet with KPI tiles and department chart; Monthly trend sheet with line chart; Data sheet with filters."),
("Author","Florenc Karaj — Junior Data Analyst | Healthcare Analytics | Berlin")]
for i,(a,b) in enumerate(notes,1):
    ws4.cell(row=i,column=1,value=a).font=Font(name="Calibri",bold=True,size=12,color=navy)
    c=ws4.cell(row=i,column=2,value=b); c.font=Font(name="Calibri",size=11); c.alignment=Alignment(wrap_text=True,vertical="top"); ws4.row_dimensions[i].height=32
ws4.column_dimensions["A"].width=22; ws4.column_dimensions["B"].width=110
out=BASE/"excel/healthcare_kpi_dashboard.xlsx"; wb.save(out)
print("overview",ov)
print("dept",dept_data)
print("saved",out)
