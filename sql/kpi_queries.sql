-- Healthcare KPI Dashboard: KPI queries
-- Each query is also saved as a CSV in outputs/ and visualised in the Excel dashboard.

-- kpi_overview
SELECT COUNT(*) AS admissions,
 ROUND(AVG(length_of_stay_days),2) AS avg_length_of_stay_days,
 ROUND(AVG(treatment_cost_eur),2) AS avg_treatment_cost_eur,
 ROUND(SUM(treatment_cost_eur),2) AS total_treatment_cost_eur,
 ROUND(100.0*AVG(readmitted_30d),2) AS readmission_rate_pct,
 ROUND(AVG(treatment_cost_eur/NULLIF(length_of_stay_days,0)),2) AS avg_cost_per_day_eur
FROM admissions;

-- kpi_by_department
SELECT department, COUNT(*) AS admissions,
 ROUND(AVG(age),1) AS avg_age,
 ROUND(AVG(length_of_stay_days),2) AS avg_length_of_stay_days,
 ROUND(AVG(treatment_cost_eur),2) AS avg_treatment_cost_eur,
 ROUND(SUM(treatment_cost_eur),2) AS total_treatment_cost_eur,
 ROUND(100.0*AVG(readmitted_30d),2) AS readmission_rate_pct
FROM admissions GROUP BY department ORDER BY admissions DESC;

-- monthly_trend
SELECT substr(admission_date,1,7) AS admission_month, COUNT(*) AS admissions,
 ROUND(AVG(length_of_stay_days),2) AS avg_length_of_stay_days,
 ROUND(AVG(treatment_cost_eur),2) AS avg_treatment_cost_eur,
 ROUND(100.0*AVG(readmitted_30d),2) AS readmission_rate_pct
FROM admissions GROUP BY admission_month ORDER BY admission_month;

-- kpi_by_age_group
SELECT CASE WHEN age<40 THEN '18-39' WHEN age<60 THEN '40-59'
 WHEN age<75 THEN '60-74' ELSE '75+' END AS age_group,
 COUNT(*) AS admissions,
 ROUND(AVG(length_of_stay_days),2) AS avg_length_of_stay_days,
 ROUND(AVG(treatment_cost_eur),2) AS avg_treatment_cost_eur,
 ROUND(100.0*AVG(readmitted_30d),2) AS readmission_rate_pct
FROM admissions GROUP BY age_group ORDER BY MIN(age);

-- readmission_drivers
SELECT department,
 CASE WHEN age>=75 THEN '75+' ELSE 'Under 75' END AS age_segment,
 COUNT(*) AS admissions,
 ROUND(100.0*AVG(readmitted_30d),2) AS readmission_rate_pct,
 ROUND(AVG(length_of_stay_days),2) AS avg_length_of_stay_days
FROM admissions GROUP BY department, age_segment
ORDER BY readmission_rate_pct DESC;

