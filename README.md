# Employee Attrition Analysis — Excel Dashboard & HR Insights

## Project Overview
This project analyzes organizational employee attrition data using **Microsoft Excel** to uncover the primary drivers of employee turnover across departments, job roles, demographics, workload, satisfaction levels, and compensation. The goal is to translate workforce metrics into actionable retention strategies for HR professionals and leadership.

### Core Business Question
> **How can the organization reduce employee attrition and improve retention across key departments and at-risk employee segments?**

---

## Executive KPI Summary

| Metric | Value | Share |
| :--- | :---: | :---: |
| **Total Employees Analyzed** | **2,925** | 100.0% |
| **Current Employees (Active)** | **2,452** | 83.83% |
| **Ex-Employees (Attrition)** | **473** | 16.17% |

---

## Workbook Structure

The Excel workbook (`Employee Attrition Analysis - Solution.xlsx`) is organized into seven structured tabs:

1. **`Dataset`** — Master employee table (`2,925` records, `41` fields) with standardized headers and calculated columns (`Attrition`, `Monthly Income`, `Income Band`).
2. **`Data Cleaning Metrics`** — Data validation checklist and summary KPI formulas (`COUNTIF`, `COUNTA`) tracking active vs. exited headcount.
3. **`Job & Organizational Factors`** — Pivot tables and charts examining turnover across **Departments**, **Job Roles**, and **Business Travel**.
4. **`Demographic Factors`** — Breakdowns by **Age Band**, **Gender**, **Marital Status**, and **Education Level**.
5. **`Work Experience & Satisfaction`** — Analysis of **Overtime**, **Job Satisfaction**, **Environment Satisfaction**, and tenure metrics.
6. **`Compensation`** — Turnover comparison across quartile-based **Income Bands** (`Low`, `Medium`, `High`) and salary hikes.
7. **`Analysis`** — Consolidated visual summary, at-risk employee profile, and actionable HR retention recommendations.

---

## Data Preparation & Excel Methodology

* **Data Standardization:** Verified unique employee records (`Employee Number`), standardized categorical labels (`Department`, `Job Role`, `Marital Status`, `Education`), and aligned attrition status indicators.
* **Calculated Fields & Formulas:**
  * **Attrition Flag:** `=IF(E2=0, "Yes", "No")`
  * **Monthly Income:** `=U2*(V2*4)` (`Hourly Income × Weekly Hours × 4`)
  * **Income Band:** `=IF(W2 <= QUARTILE.INC(W:W, 1), "Low", IF(W2 <= QUARTILE.INC(W:W, 3), "Medium", "High"))`
  * **Headcount & Attrition Rate:** `COUNTIF` and `COUNTA` aggregations on `Data Cleaning Metrics`.
* **Analytical Tools:** Pivot Tables, Pivot Charts (bar charts, column charts, pie/doughnut shares), and quartile segmentation.

---

## Key Analytical Findings

### 1. Departmental & Job Role Turnover
* **Sales** experiences the highest departmental attrition at **20.72%** (`185` exits out of `893`), followed by **HR** at **19.05%** (`24` of `126`) and **R&D** at **13.85%** (`264` of `1,906`).
* At the role level, **Sales Representatives (40.48%)**, **Laboratory Technicians (23.97%)**, and **Human Resources (23.08%)** face the highest turnover, whereas leadership roles such as **Research Directors (2.50%)** and **Managers (4.90%)** show strong retention.

| Department | Total Employees | Ex-Employees | Attrition Rate |
| :--- | :---: | :---: | :---: |
| **Sales** | 893 | 185 | 20.72% |
| **HR** | 126 | 24 | 19.05% |
| **R&D** | 1,906 | 264 | 13.85% |

### 2. Demographic Risk Patterns
* **Age:** Younger employees leave at substantially higher rates—**Under 25 (39.18%)** and **25–34 (20.31%)**—compared to mid-career cohorts (**35–44** at **9.95%** and **45–54** at **10.22%**).
* **Marital Status & Gender:** **Single employees** show more than double the attrition rate (**25.37%**) of **Married (12.54%)** or **Divorced (10.45%)** staff. Male attrition (**17.10%**) is slightly higher than female attrition (**14.77%**).

### 3. Overtime & Workplace Satisfaction
* **Overtime Impact:** Employees working overtime leave at **30.59%**—nearly **3× higher** than employees without overtime (**10.49%**).
* **Satisfaction Scores:** Low satisfaction strongly correlates with exits—employees rating **Environment Satisfaction = 1** leave at **25.53%** (vs. **13.43%** at rating `4`), and those rating **Job Satisfaction = 1** leave at **22.92%** (vs. **11.45%** at rating `4`).

### 4. Compensation Dynamics
* Attrition rates remain relatively consistent across quartile income bands—**Medium (16.60%)**, **High (16.22%)**, and **Low (15.26%)**—indicating that workload, manager support, and career progression play a larger role in turnover than base pay alone.

---

## Actionable HR Recommendations

1. **Rebalance Overtime in High-Turnover Roles:** Audit workload and staffing capacity for **Sales Representatives** (`40.48%` attrition) and **Laboratory Technicians** (`23.97%` attrition) to curb the **30.59%** overtime turnover rate.
2. **Launch Targeted Stay Interviews for Low-Satisfaction Staff:** Proactively engage employees scoring `1` on **Environment Satisfaction** (`25.53%` attrition) or **Job Satisfaction** (`22.92%` attrition) to address workplace blockers early.
3. **Build Early-Career Mentorship & Growth Tracks:** Introduce structured onboarding, skill development, and promotion milestones aimed at **Under-35** and **Single** employees.
4. **Enhance Exit Tracking for Future Analysis:** Capture exit dates and voluntary vs. involuntary departure reasons in future HR datasets to track quarterly retention trends.

---

## Repository Contents
* `Employee Attrition Analysis - Solution.xlsx` — Complete Excel workbook with cleaned data, formulas, pivot tables, charts, and HR analysis.
* `README.md` — Project documentation, KPI summary, methodology, findings, and recommendations.
