# 🏥 Healthcare Fraud Detection & Claims Analysis

**Healthcare insurance claims preprocessing and fraud risk analytics using Excel and Power BI to uncover high-cost, duplicate, and weekend billing anomalies.**

## 📌 Project Overview

This project focuses on cleaning, standardizing, and enriching healthcare insurance claims data (**4,000 records**). By comparing the raw dataset (**14 columns**) with the preprocessed dataset (**23 columns**), raw medical codes and dates were transformed into clear, business-ready features. Using **Microsoft Excel** and **Power BI**, billing patterns were analyzed to build interactive dashboards that identify duplicate claims, high-cost anomalies, and fraud risk levels (*Low, Medium, High*).

* **Project Domain:** Healthcare Analytics & Insurance Fraud Detection (HealthTech / FinTech)

* **Problem Statement:** Healthcare insurance fraud—such as double billing, inflated procedure costs, and unusual weekend billing patterns—causes major financial losses. Adding plain-English medical descriptions and analyzing claim trends helps auditors rapidly flag suspicious claims and reduce leakage.

## 🎯 Objectives

1. **Data Cleaning & Standardization:** Verify that all 4,000 records are complete (0 missing values, 0 duplicate Claim IDs) and convert dates into a standard ISO format (`YYYY-MM-DD`).

2. **Medical Code Enrichment:** Add plain-English descriptions for `Diagnosis_Code` (ICD-10) and `Procedure_Code` (CPT) using verified medical coding sources.

3. **Feature Engineering:** Create 9 new columns in Excel covering claim dates (`Year`, `Month`, `Day`), patient `Age_Group`, patient and provider claim frequencies, and `Unpaid_Balance`.

4. **Power BI Analytics & DAX Modeling:** Build dynamic DAX KPIs to measure claim volume, financial exposure, duplicate rates, and weekend service anomalies.

5. **Dashboard & Visualization:** Build interactive Excel and Power BI dashboards to track fraud risk distribution, billing trends, and actionable audit priorities.

## 📊 Dataset Summary

| Attribute | Details | 
| ----- | ----- | 
| **Dataset Name** | Healthcare Fraud Dataset (4,000 records) | 
| **Source** | [Kaggle - Healthcare Fraud Dataset](https://www.kaggle.com/datasets/lirezammack/healthcare-fraud/data?select=Healthcare_Fraud_Dataset_4000.csv) | 
| **External Reference Enrichment** | Created `Procedure_Description` and `Diagnosis_Description` by researching standard CPT and ICD-10 medical coding references. | 
| **Target Variable (`Fraud_Risk`)** | **Low Risk:** 1,914 claims (47.85%) • **Medium Risk:** 1,484 claims (37.10%) • **High Risk:** 602 claims (15.05%) | 

## 📁 Files in Repository

| File Name | Format | Size | Description | 
| ----- | ----- | ----- | ----- | 
| `Healthcare_Fraud_Dataset_4000.csv` | CSV | 4,000 rows × 14 columns | Original raw dataset from Kaggle with unedited claim, billing, patient, and fraud flag columns. | 
| `Preprocessed Healthcare_Fraud_Dataset_4000.xlsx` | Excel (`.xlsx`) | 4,000 rows × 23 columns | Cleaned and enriched dataset containing all 14 original columns plus 9 newly added columns. | 
| `Healthcare_Fraud_Dashboard.pbix` | Power BI (`.pbix`) | Interactive Report | Power BI data model, DAX measures, and multi-visual fraud analytics dashboard. | 
| `README.md` | Markdown | — | Complete project guide, raw vs. preprocessed comparison, lookup tables, Excel formulas, DAX measures, data dictionary, and insights. | 

## 🔄 Raw vs. Preprocessed Data Comparison

| Feature / Metric | Raw Dataset (`.csv`) | Preprocessed Dataset (`.xlsx`) | Summary of Change | 
| ----- | ----- | ----- | ----- | 
| **Total Rows** | 4,000 | 4,000 | No rows removed (0 duplicates, 0 missing values). | 
| **Total Columns** | 14 | 23 | 9 new columns added for deeper analysis. | 
| **Claim_Date Format** | Text (`M/D/YYYY`, e.g., `5/26/2025`) | Standardized Date (`YYYY-MM-DD`, e.g., `2025-05-26`) | Standardized for accurate chronological sorting and time-series filtering. | 
| **Medical Descriptions** | Codes only (`Diagnosis_Code`, `Procedure_Code`) | Added `Diagnosis_Description` & `Procedure_Description` | Mapped 7 diagnosis codes and 8 procedure codes to plain-English names. | 
| **Date Breakdown** | Single date column | Added `Claim_Year`, `Claim_Month`, `Claim_Day` | Split date into year (2024–2025), month name, and weekday name. | 
| **Age Grouping** | Numeric `Patient_Age` (18–90) | Added `Age_Group` | Grouped into Youth (637), Middle Aged (1,693), and Senior Citizen (1,670). | 
| **Claim Frequencies** | Individual claim rows only | Added `Patient_Claim_Freq` & `Provider_Claim_Freq` | Counted total claims per patient (1–7) and per provider (6–29). | 
| **Financial Gap** | `Claim_Amount` & `Paid_Amount` | Added `Unpaid_Balance` | Calculated unpaid difference (`Claim_Amount - Paid_Amount`). | 

## 🧹 Data Cleaning & Standardization Process

1. **Data Quality Check:** Verified all 4,000 rows across the 14 original columns—confirmed 0 blank cells and 4,000 unique `Claim_ID` values.

2. **Date Standardization:** Converted `Claim_Date` from `M/D/YYYY` text format into standard `YYYY-MM-DD` date format and extracted `Claim_Year`, `Claim_Month`, and `Claim_Day`.

3. **Medical Code Lookup:** Researched standard ICD-10 and CPT definitions and mapped them into `Diagnosis_Description` and `Procedure_Description`.

4. **Patient & Provider Grouping:** Grouped `Patient_Age` into three life-stage brackets (*Youth*, *Middle Aged*, *Senior Citizen*) and counted total claims per patient and per provider.

5. **Financial Calculation:** Added `Unpaid_Balance` to measure the exact dollar gap between the billed amount (`Claim_Amount`) and reimbursed amount (`Paid_Amount`).

## 🛠️ Excel Functions Used

| Excel Function | Column(s) Created / Task | Simple Explanation | 
| ----- | ----- | ----- | 
| `VLOOKUP` / `XLOOKUP` | `Diagnosis_Description`, `Procedure_Description` | Matched diagnosis and procedure codes with lookup tables to pull in text descriptions. | 
| `YEAR` | `Claim_Year` | Extracted the year (2024 or 2025) from `Claim_Date` (`=YEAR(D2)`). | 
| `TEXT` | `Claim_Month`, `Claim_Day` | Extracted the full month name (`=TEXT(D2, "mmmm")`) and day name (`=TEXT(D2, "dddd")`). | 
| `IF` | `Age_Group`, `High_Cost_Flag` | Grouped ages (`<30` = Youth, `30–59` = Middle Aged, `60+` = Senior Citizen) and flagged claims over \$10,000. | 
| `COUNTIF` | `Patient_Claim_Freq`, `Provider_Claim_Freq` | Counted how many total claims each patient (`=COUNTIF($B$2:$B$4001, B2)`) and provider (`=COUNTIF($C$2:$C$4001, C2)`) had. | 
| `Subtraction (-)` | `Unpaid_Balance` | Subtracted `Paid_Amount` from `Claim_Amount` (`=G2-H2`). | 
| `COUNTIFS` / `SUMIFS` / `AVERAGEIFS` | Excel Dashboard KPIs | Summarized claim counts, total billed dollars, and averages by risk level and category. | 

## 📐 Power BI DAX Measures

To power dynamic KPI cards, trend lines, and cross-filtering in Power BI, the following DAX measures were created on the `Healthcare_Fraud_Data` table:

### 1. Volume & Utilization Metrics

```dax
Total Claims = COUNT(Healthcare_Fraud_Data[Claim_ID])

Average visits (30D) = AVERAGE(Healthcare_Fraud_Data[Visit_Count_30D])
```

### 2. Financial Exposure Metrics

```dax
Total Claimed Amount = SUM(Healthcare_Fraud_Data[Claim_Amount])

Total Paid Amount = SUM(Healthcare_Fraud_Data[Paid_Amount])

Total Unpaid Balance = SUM(Healthcare_Fraud_Data[Unpaid_Balance])
```

### 3. Fraud & Anomaly Risk Indicators

```dax
High Fraud Risk Claims = 
CALCULATE(
    COUNT(Healthcare_Fraud_Data[Claim_ID]),
    Healthcare_Fraud_Data[Fraud_Risk] = "High"
)

High Risk % = DIVIDE([High Fraud Risk Claims], [Total Claims], 0)

Suspected Duplicate Claims = 
CALCULATE(
    COUNT(Healthcare_Fraud_Data[Claim_ID]),
    Healthcare_Fraud_Data[Duplicate_Claim_Flag] = 1
)

Duplicate Claim Rate % = DIVIDE([Suspected Duplicate Claims], [Total Claims], 0)

Weekend Service Rate % = 
DIVIDE(
    CALCULATE(
        COUNT(Healthcare_Fraud_Data[Claim_ID]), 
        Healthcare_Fraud_Data[Weekend_Service_Flag] = 1
    ), 
    [Total Claims], 
    0
)
```

## 🩺 Added Medical Code Lookup Tables

### 1. Diagnosis Code Mapping (`Diagnosis_Code` → `Diagnosis_Description`)

| Diagnosis_Code | Diagnosis_Description | 
| ----- | ----- | 
| `E11.9` | Type 2 Diabetes Mellitus without Complications | 
| `I10` | Essential (Primary) Hypertension | 
| `J18.9` | Pneumonia, Unspecified Organism | 
| `M54.5` | Low Back Pain | 
| `N39.0` | Urinary Tract Infection, Site Not Specified | 
| `R07.9` | Chest Pain, Unspecified | 
| `Z00.00` | Encounter for General Adult Medical Exam | 

### 2. Procedure Code Mapping (`Procedure_Code` → `Procedure_Description`)

| Procedure_Code | Procedure_Description | 
| ----- | ----- | 
| `27447` | Total Knee Arthroplasty (Orthopedic Surgery) | 
| `70450` | CT Head/Brain without Contrast | 
| `71020` | Chest X-Ray | 
| `80053` | Comprehensive Metabolic Panel | 
| `93000` | Electrocardiogram (ECG/EKG) Complete | 
| `99213` | Office/Outpatient Visit - Est. Patient | 
| `99214` | Office/Outpatient Visit - Est. Patient | 
| `99215` | Office/Outpatient Visit - Est. Patient | 

## 📖 Data Dictionary (23 Total Columns)

### A. Original Raw Columns (14 Columns)

| Column Name | Data Type | Simple Description | 
| ----- | ----- | ----- | 
| `Claim_ID` | Text | Unique ID for each insurance claim (e.g., `CLM_00001`). | 
| `Patient_ID` | Text | Unique ID for each patient (1,987 unique patients). | 
| `Provider_ID` | Text | Unique ID for each doctor or hospital (234 unique providers). | 
| `Claim_Date` | Date | Date the medical visit or service happened (`2024-01-01` to `2025-12-31`). | 
| `Diagnosis_Code` | Text | Medical diagnosis code (7 unique codes). | 
| `Procedure_Code` | Number | Medical procedure/treatment code (8 unique codes). | 
| `Claim_Amount` | Decimal | Total bill amount charged by the provider (\$). | 
| `Paid_Amount` | Decimal | Amount paid by the insurance company (\$). | 
| `Patient_Age` | Number | Age of the patient in years (18 to 90). | 
| `Visit_Count_30D` | Number | Number of visits by the patient in the last 30 days (1 to 9). | 
| `Duplicate_Claim_Flag` | Flag (0/1) | `1` = Suspected duplicate/double-billed claim (1,029 claims), `0` = Normal (2,971 claims). | 
| `High_Cost_Flag` | Flag (0/1) | `1` = Claim amount is over \$10,000 (1,354 claims), `0` = \$10,000 or less (2,646 claims). | 
| `Weekend_Service_Flag` | Flag (0/1) | `1` = Billed as a weekend service (2,002 claims), `0` = Weekday service (1,998 claims). | 
| `Fraud_Risk` | Category | Fraud risk rating: **Low** (1,914), **Medium** (1,484), or **High** (602). | 

### B. Newly Added Columns in Preprocessed Sheet (9 Columns)

| Column Name | Data Type | Simple Description | 
| ----- | ----- | ----- | 
| `Procedure_Description` | Text | Plain-English name of the medical procedure mapped from `Procedure_Code`. | 
| `Diagnosis_Description` | Text | Plain-English name of the medical condition mapped from `Diagnosis_Code`. | 
| `Claim_Year` | Number | Year of the claim (2024 or 2025). | 
| `Claim_Month` | Text | Full month name of the claim (January to December). | 
| `Claim_Day` | Text | Day of the week (Monday to Sunday). | 
| `Age_Group` | Category | Age bracket: **Youth** (18–29, 637 claims), **Middle Aged** (30–59, 1,693 claims), or **Senior Citizen** (60–90, 1,670 claims). | 
| `Patient_Claim_Freq` | Number | Total number of claims submitted for that `Patient_ID` (1 to 7). | 
| `Provider_Claim_Freq` | Number | Total number of claims submitted by that `Provider_ID` (6 to 29). | 
| `Unpaid_Balance` | Decimal | Remaining unpaid balance (`Claim_Amount - Paid_Amount`, ranging from \$0 to \$7,333.68). | 

## 📈 Dashboard Overview (Excel & Power BI)

The interactive dashboards are structured into three analytical views to give fraud investigators both a macro overview and claim-level drill-down capability:

1. **Executive KPI Banner:** Displays real-time totals for **Total Claims (4,000)**, **Total Claimed Amount**, **Total Paid Amount**, **Total Unpaid Balance**, **High Risk % (15.05%)**, **Duplicate Claim Rate % (25.73%)**, and **Weekend Service Rate % (50.05%)**.

2. **Fraud Risk & Anomaly Breakdown:**

   * *Donut / Bar Charts:* Segmenting claims across `Fraud_Risk` levels (*Low*, *Medium*, *High*) and comparing `Claim_Amount` vs. `Paid_Amount` by medical procedure.

   * *Temporal & Day-of-Week Analysis:* Visualizing claim spikes across `Claim_Month` and `Claim_Day` to highlight irregular weekend billing.

3. **Provider & Patient Outlier Matrix:** Interactive slicers (`Claim_Year`, `Fraud_Risk`, `Age_Group`, `Diagnosis_Description`) paired with a drill-down table flagging repeat providers (`Provider_Claim_Freq` up to 29) and high-frequency patients (`Visit_Count_30D` up to 9).

## 🖼️ Dashboard Previews & Screenshots

> **Note:** Replace the image paths below (`images/...`) with your uploaded dashboard screenshot filenames in your repository.

### 1. Power BI Interactive Fraud Analytics Dashboard
*Overview of KPI cards, fraud risk distribution, weekend service trends, and high-cost procedure breakdowns.*

![Power BI Dashboard Overview](images/powerbi_dashboard_overview.png)

---

### 2. Power BI Anomaly & Provider Drill-Down View
*Detailed analysis of duplicate claims, unpaid balances, and high-frequency provider/patient outliers.*

![Power BI Anomaly Analysis](images/powerbi_anomaly_view.png)

---

### 3. Microsoft Excel Summary & Pivot Dashboard
*Excel-based KPI summary and dynamic pivot charts built on the preprocessed 23-column dataset.*

![Excel Dashboard](images/excel_dashboard.png)

## 🔍 Key Analytical Insights

* **Elevated High-Risk Exposure:** Out of 4,000 total claims, **602 claims (15.05%)** are categorized as **High Fraud Risk**, while another **1,484 claims (37.10%)** fall under **Medium Risk**—meaning over half (52.15%) of all claims warrant varying levels of automated or manual review.

* **Widespread Duplicate Billing Anomaly:** Exactly **1,029 claims (25.73%)** triggered the `Duplicate_Claim_Flag`, indicating a systemic issue with double-submitted bills across providers.

* **Unusual Weekend Billing Volume:** Slightly over half of all claims (**2,002 claims / 50.05%**) were billed with a `Weekend_Service_Flag`. Routine outpatient visits (`99213`–`99215`) and general medical exams (`Z00.00`) billed on weekends represent a primary red flag for phantom billing or upcoding.

* **High-Cost Procedure Concentration:** **1,354 claims (33.85%)** exceeded the **\$10,000** threshold (`High_Cost_Flag`), heavily driven by complex procedures such as *Total Knee Arthroplasty (`27447`)* and *CT Head/Brain Scans (`70450`)*.

* **Demographic & Frequency Patterns:** *Middle Aged* (42.33%) and *Senior Citizen* (41.75%) patients account for **84.08%** of total claim volume. Additionally, high `Visit_Count_30D` (up to 9 visits/month) and elevated `Provider_Claim_Freq` (up to 29 claims) correlate strongly with elevated risk tiers.

## 💡 Proposed Solutions & Audit Recommendations

1. **Automated Pre-Payment Duplicate Blocking:** Implement rule-based validation in the claims adjudication pipeline to automatically hold or reject claims matching an existing `Patient_ID`, `Provider_ID`, `Procedure_Code`, and `Claim_Date` (`Duplicate_Claim_Flag = 1`).

2. **Weekend Outpatient Audit Triggers:** Flag non-emergency CPT codes (such as routine office visits `99213`–`99215` or general exams `Z00.00`) submitted on Saturdays and Sundays (`Weekend_Service_Flag = 1`) for mandatory clinical documentation review.

3. **Tiered High-Cost & Unpaid Balance Thresholds:** Require secondary medical necessity sign-off for claims exceeding **\$10,000** or exhibiting high `Unpaid_Balance` gaps (up to \$7,333.68) to prevent upcoding and inflated billing.

4. **Provider Outlier Scorecards:** Monitor providers in the top decile of `Provider_Claim_Freq` (approaching 29 claims) and high duplicate rates to prioritize targeted Special Investigations Unit (SIU) audits.

## 🏁 Conclusion

This mini-project demonstrates how structured data preprocessing in **Excel** combined with dynamic **DAX modeling and visualization in Power BI** transforms raw, cryptic healthcare claims into actionable fraud intelligence. By enriching raw ICD-10 and CPT codes into plain-English descriptions and engineering temporal, demographic, and frequency features, insurance auditors can immediately isolate high-risk claims, curb duplicate billing leakage, and streamline financial recovery.
