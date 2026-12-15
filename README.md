# healthcare-fraud-detection-analysis Mini Project
Healthcare insurance claims preprocessing and fraud risk analytics using Excel and Power BI to uncover high-cost, duplicate, and weekend billing anomalies.
# Healthcare Fraud Detection & Claims Analysis

## 📌 Project Overview
This project focuses on cleaning, standardizing, and enriching healthcare insurance claims data (**4,000 records**). By comparing the raw dataset (**14 columns**) with the preprocessed dataset (**23 columns**), raw medical codes and dates were transformed into clear, business-ready features. Using **Microsoft Excel** and **Power BI**, billing patterns were analyzed to build interactive dashboards that identify duplicate claims, high-cost anomalies, and fraud risk levels (`Low`, `Medium`, `High`).

* **Project Domain:** Healthcare Analytics & Insurance Fraud Detection (HealthTech / FinTech)
* **Problem Statement:** Healthcare insurance fraud—such as double billing, inflated procedure costs, and unusual billing patterns—causes major financial losses. Adding plain-English medical descriptions and analyzing claim trends helps auditors rapidly flag suspicious claims.

---

## 🎯 Objectives
1. **Data Cleaning & Standardization:** Verify that all 4,000 records are complete (`0` missing values, `0` duplicate claims) and convert dates into a standard format (`YYYY-MM-DD`).
2. **Medical Code Enrichment:** Add plain-English descriptions for `Diagnosis_Code` (ICD-10) and `Procedure_Code` (CPT) using verified medical coding sources.
3. **Feature Engineering:** Create 9 new columns in Excel covering claim dates (`Year`, `Month`, `Day`), patient `Age_Group`, patient and provider claim counts, and `Unpaid_Balance`.
4. **Dashboard & Visualization:** Build interactive Excel and Power BI dashboards to track fraud risk distribution and billing trends.

---

## 📊 Dataset Summary

| Attribute | Details |
| :--- | :--- |
| **Dataset Name** | Healthcare Fraud Dataset (4,000 records) |
| **Source** | https://www.kaggle.com/datasets/lirezammack/healthcare-fraud/data?select=Healthcare_Fraud_Dataset_4000.csv |
| **External Reference Enrichment** | Created `Procedure_Description` and `Diagnosis_Description` by researching standard CPT and ICD-10 medical coding references. |
| **Target Variable (`Fraud_Risk`)** | **Low Risk:** 1,914 claims (47.85%) • **Medium Risk:** 1,484 claims (37.10%) • **High Risk:** 602 claims (15.05%) |

---

## 📁 Files in Repository

| File Name | Format | Size | Description |
| :--- | :--- | :--- | :--- |
| `Healthcare_Fraud_Dataset_4000.csv` | CSV | 4,000 rows × 14 columns | Original raw dataset from Kaggle with unedited claim, billing, patient, and fraud flag columns. |
| `Preprocessed Healthcare_Fraud_Dataset_4000.xlsx` | Excel (`.xlsx`) | 4,000 rows × 23 columns | Cleaned and enriched dataset containing all 14 original columns plus 9 newly added columns. |
| `README.md` | Markdown | — | Complete project guide, raw vs. preprocessed comparison, lookup tables, Excel formulas, and data dictionary. |

---

## 🔄 Raw vs. Preprocessed Data Comparison

| Feature / Metric | Raw Dataset (`.csv`) | Preprocessed Dataset (`.xlsx`) | Summary of Change |
| :--- | :--- | :--- | :--- |
| **Total Rows** | 4,000 | 4,000 | No rows removed (`0` duplicates, `0` missing values). |
| **Total Columns** | 14 | 23 | 9 new columns added for deeper analysis. |
| **Claim_Date Format** | Text (`M/D/YYYY`, e.g., `5/26/2025`) | Standardized Date (`YYYY-MM-DD`, e.g., `2025-05-26`) | Standardized for accurate sorting and filtering. |
| **Medical Descriptions** | Codes only (`Diagnosis_Code`, `Procedure_Code`) | Added `Diagnosis_Description` & `Procedure_Description` | Mapped 7 diagnosis codes and 8 procedure codes to plain-English names. |
| **Date Breakdown** | Single date column | Added `Claim_Year`, `Claim_Month`, `Claim_Day` | Split date into year (`2024–2025`), month name, and weekday name. |
| **Age Grouping** | Numeric `Patient_Age` (`18–90`) | Added `Age_Group` | Grouped into Youth (`637`), Middle Aged (`1,693`), and Senior Citizen (`1,670`). |
| **Claim Frequencies** | Individual claim rows only | Added `Patient_Claim_Freq` & `Provider_Claim_Freq` | Counted total claims per patient (`1–7`) and per provider (`6–29`). |
| **Financial Gap** | `Claim_Amount` & `Paid_Amount` | Added `Unpaid_Balance` | Calculated unpaid difference (`Claim_Amount - Paid_Amount`). |

---

## 🧹 Data Cleaning & Standardization Process
1. **Data Quality Check:** Checked all 4,000 rows across the 14 original columns—confirmed `0` blank cells and `4,000` unique `Claim_ID`s.
2. **Date Standardization:** Converted `Claim_Date` from `M/D/YYYY` text format into standard `YYYY-MM-DD` date format and extracted `Claim_Year`, `Claim_Month`, and `Claim_Day`.
3. **Medical Code Lookup:** Researched standard ICD-10 and CPT definitions and mapped them into `Diagnosis_Description` and `Procedure_Description`.
4. **Patient & Provider Grouping:** Grouped `Patient_Age` into three life-stage brackets (`Youth`, `Middle Aged`, `Senior Citizen`) and counted total claims per patient and per provider.
5. **Financial Calculation:** Added `Unpaid_Balance` to measure the exact dollar gap between the billed amount (`Claim_Amount`) and reimbursed amount (`Paid_Amount`).

---

## 🛠️ Excel Functions Used

| Excel Function | Column(s) Created / Task | Simple Explanation |
| :--- | :--- | :--- |
| **`VLOOKUP` / `XLOOKUP`** | `Diagnosis_Description`, `Procedure_Description` | Matched diagnosis and procedure codes with lookup tables to pull in text descriptions. |
| **`YEAR`** | `Claim_Year` | Extracted the year (`2024` or `2025`) from `Claim_Date` (`=YEAR(D2)`). |
| **`TEXT`** | `Claim_Month`, `Claim_Day` | Extracted the full month name (`=TEXT(D2, "mmmm")`) and day name (`=TEXT(D2, "dddd")`). |
| **`IF`** | `Age_Group`, `High_Cost_Flag` | Grouped ages (`<30` = Youth, `30–59` = Middle Aged, `60+` = Senior Citizen) and flagged claims over `$10,000`. |
| **`COUNTIF`** | `Patient_Claim_Freq`, `Provider_Claim_Freq` | Counted how many total claims each patient (`=COUNTIF($B$2:$B$4001, B2)`) and provider (`=COUNTIF($C$2:$C$4001, C2)`) had. |
| **Subtraction (`-`)** | `Unpaid_Balance` | Subtracted `Paid_Amount` from `Claim_Amount` (`=G2-H2`). |
| **`COUNTIFS` / `SUMIFS` / `AVERAGEIFS`** | Excel Dashboard KPIs | Summarized claim counts, total billed dollars, and averages by risk level and category. |

---

## 🩺 Added Medical Code Lookup Tables

### 1. Diagnosis Code Mapping (`Diagnosis_Code` → `Diagnosis_Description`)

| Diagnosis_Code | Diagnosis_Description |
| :--- | :--- |
| `E11.9` | Type 2 Diabetes Mellitus without Complications |
| `I10` | Essential (Primary) Hypertension |
| `J18.9` | Pneumonia, Unspecified Organism |
| `M54.5` | Low Back Pain |
| `N39.0` | Urinary Tract Infection, Site Not Specified |
| `R07.9` | Chest Pain, Unspecified |
| `Z00.00` | Encounter for General Adult Medical Exam |

### 2. Procedure Code Mapping (`Procedure_Code` → `Procedure_Description`)

| Procedure_Code | Procedure_Description |
| :--- | :--- |
| `27447` | Total Knee Arthroplasty (Orthopedic Surgery) |
| `70450` | CT Head/Brain without Contrast |
| `71020` | Chest X-Ray |
| `80053` | Comprehensive Metabolic Panel |
| `93000` | Electrocardiogram (ECG/EKG) Complete |
| `99213` | Office/Outpatient Visit - Est. Patient |
| `99214` | Office/Outpatient Visit - Est. Patient |
| `99215` | Office/Outpatient Visit - Est. Patient |

---

## 📖 Data Dictionary (23 Total Columns)

### A. Original Raw Columns (14 Columns)

| Column Name | Data Type | Simple Description |
| :--- | :--- | :--- |
| `Claim_ID` | Text | Unique ID for each insurance claim (e.g., `CLM_00001`). |
| `Patient_ID` | Text | Unique ID for each patient (`1,987` unique patients). |
| `Provider_ID` | Text | Unique ID for each doctor or hospital (`234` unique providers). |
| `Claim_Date` | Date | Date the medical visit or service happened (`2024-01-01` to `2025-12-31`). |
| `Diagnosis_Code` | Text | Medical diagnosis code (`7` unique codes). |
| `Procedure_Code` | Number | Medical procedure/treatment code (`8` unique codes). |
| `Claim_Amount` | Decimal | Total bill amount charged by the provider (`$`). |
| `Paid_Amount` | Decimal | Amount paid by the insurance company (`$`). |
| `Patient_Age` | Number | Age of the patient in years (`18` to `90`). |
| `Visit_Count_30D` | Number | Number of visits by the patient in the last 30 days (`1` to `9`). |
| `Duplicate_Claim_Flag` | Flag (`0/1`) | `1` = Suspected duplicate/double-billed claim (`1,029` claims), `0` = Normal (`2,971` claims). |
| `High_Cost_Flag` | Flag (`0/1`) | `1` = Claim amount is over `$10,000` (`1,354` claims), `0` = `$10,000` or less (`2,646` claims). |
| `Weekend_Service_Flag` | Flag (`0/1`) | `1` = Billed as a weekend service (`2,002` claims), `0` = Weekday service (`1,998` claims). |
| `Fraud_Risk` | Category | Fraud risk rating: `Low` (`1,914`), `Medium` (`1,484`), or `High` (`602`). |

### B. Newly Added Columns in Preprocessed Sheet (9 Columns)

| Column Name | Data Type | Simple Description |
| :--- | :--- | :--- |
| `Procedure_Description` | Text | Plain-English name of the medical procedure mapped from `Procedure_Code`. |
| `Diagnosis_Description` | Text | Plain-English name of the medical condition mapped from `Diagnosis_Code`. |
| `Claim_Year` | Number | Year of the claim (`2024` or `2025`). |
| `Claim_Month` | Text | Full month name of the claim (`January` to `December`). |
| `Claim_Day` | Text | Day of the week (`Monday` to `Sunday`). |
| `Age_Group` | Category | Age bracket: `Youth` (`18–29`, 637 claims), `Middle Aged` (`30–59`, 1,693 claims), or `Senior Citizen` (`60–90`, 1,670 claims). |
| `Patient_Claim_Freq` | Number | Total number of claims submitted for that `Patient_ID` (`1` to `7`). |
| `Provider_Claim_Freq` | Number | Total number of claims submitted by that `Provider_ID` (`6` to `29`). |
| `Unpaid_Balance` | Decimal | Remaining unpaid balance (`Claim_Amount - Paid_Amount`, ranging from `$0` to `$7,333.68`). |
