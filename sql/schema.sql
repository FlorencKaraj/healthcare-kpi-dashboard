-- Healthcare KPI Dashboard: table definition (SQLite / standard SQL)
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
