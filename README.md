# 📊 Excel Data Analytics & Dashboard Portfolio

A structured collection of interactive Microsoft Excel dashboards, automated business forms, operational trackers, and formula/ETL practice workbooks built to transform raw spreadsheet data into actionable visual insights.

 📂 Repository Contents
| # | Folder Name | Focus Area |
|---|---|---|
| 1 | [Student-Performance-Dashboard](#1-student-performance-dashboard) | Academic & Student Analytics |
| 2 | [Sales-Performance-Dashboard](#2-sales-performance-dashboard) | Sales & Target Performance |
| 3 | [Sales-Dashboard](#3-sales-dashboard) | Sales & Revenue Overview |
| 4 | [Project-Management-Dashboard](#4-project-management-dashboard) | Project Tracking & Delivery |
| 5 | [Northwind-Traders-Monthly-Performance](#5-northwind-traders-monthly-performance) | Monthly Order & Business Performance |
| 6 | [IT-Expenditure-Dashboard](#6-it-expenditure-dashboard) | IT Budget & Expense Tracking |
| 7 | [Daily-Sales-Dashboard](#7-daily-sales-dashboard) | Daily Revenue & Sales Monitoring |
| 8 | [Macros-Order-Form](#8-macros-order-form) | Automated Order Entry (VBA Macros) |
| 9 | [Tracker](#9-tracker) | Operational & Task Tracking |
| 10 | [Power-Query](#10-power-query) | Data Cleaning & Transformation |
| 11 | [Financial-Function-Practice](#11-financial-function-practice) | Financial Modeling & Functions |
| 12 | [IF-Practice](#12-if-practice) | Conditional Logic & Rule Modeling |
| 13 | [Conditional-Formatting](#13-conditional-formatting) | Dynamic Visual Highlighting |

---

 1. Student-Performance-Dashboard
🎓 Student Performance Analytics Dashboard  
An interactive Excel dashboard built to analyze student academic results, subject-wise scores, and overall performance trends.

Short Description / Purpose: Designed to help educators and academic coordinators evaluate student grades, compare subject performance, and identify areas where students require academic support.
Tech Stack:
  * 📊 **Microsoft Excel** – Primary analytics and dashboard reporting environment.
  * 📈 **Pivot Tables & Charts** – Dynamic aggregation and visual comparison of student scores.
  * 🧮 **Excel Formulas (`IF`, `AVERAGEIFS`, `COUNTIFS`)** – Grade classification and summary KPI calculations.
  * 🎨 **Conditional Formatting & Slicers** – Interactive filtering and visual score highlighting.
  * 📁 **File Format** – `.xlsx` for workbook analysis and `.png` for dashboard previews.
* **Data Source:** Structured student academic performance dataset containing student records, subjects, and assessment scores (included inside `./Student-Performance-Dashboard`).
* **Features / Highlights:**
  * **Business Problem:** Raw mark sheets make it difficult to quickly identify underperforming subjects, track pass/fail distributions, or compare cohorts.
  * **Goal of the Dashboard:** Provide a clear, interactive summary of overall class performance, top performers, and subject-level trends.
  * **Walkthrough of Key Visuals:**
    * **Key KPI Cards:** Total students, overall average score, pass rate, and top score metrics.
    * **Subject & Grade Breakdown Charts:** Visual comparison of scores across subjects and grade brackets.
    * **Interactive Slicers:** Filter results dynamically by class, subject, or performance category.
  * **Business Impact & Insights:** Enables educators to spot low-scoring subjects early and target academic interventions effectively.
* **Screenshots / Demos:**  
  ![Student Performance Dashboard](./Student-Performance-Dashboard/dashboard.png)

---

## 2. Sales-Performance-Dashboard
**📈 Sales Performance Analytics Dashboard**  
An interactive Excel dashboard designed to evaluate sales performance, regional trends, and target achievement.

* **Short Description / Purpose:** Built to help sales managers track revenue generation, compare performance across categories or regions, and measure actual results against sales targets.
* **Tech Stack:**
  * 📊 **Microsoft Excel** – Dashboard design and interactive reporting.
  * 🔄 **Pivot Tables & Pivot Charts** – Multi-dimensional sales summarization.
  * 🔍 **Lookup & Aggregation Formulas** – Dynamic KPI and variance calculations.
  * 🎛️ **Interactive Slicers** – Real-time filtering by region, period, or product category.
  * 📁 **File Format** – `.xlsx` workbook and `.png` dashboard preview.
* **Data Source:** Sales transaction and performance dataset stored inside `./Sales-Performance-Dashboard`.
* **Features / Highlights:**
  * **Business Problem:** Tracking sales performance across multiple products and periods in static tables obscures high-performing segments and revenue gaps.
  * **Goal of the Dashboard:** Deliver an executive-ready view of revenue trends, top-performing segments, and target attainment.
  * **Walkthrough of Key Visuals:**
    * **Executive KPI Summary:** Total sales, target vs. actual variance, and growth metrics.
    * **Trend & Comparison Visuals:** Monthly sales progression and category/regional performance rankings.
    * **Filter Controls:** Slicers for slicing performance by time period and segment.
  * **Business Impact & Insights:** Supports data-driven sales reviews, quota adjustments, and focus on high-margin categories.
* **Screenshots / Demos:**  
  ![Sales Performance Dashboard](./Sales-Performance-Dashboard/dashboard.png)

---

## 3. Sales-Dashboard
**💼 Retail & Business Sales Dashboard**  
A visual Excel reporting dashboard focused on summarizing core sales metrics, product mix, and revenue distribution.

* **Short Description / Purpose:** Provides stakeholders with a consolidated view of total sales, order volume, and category-level revenue contribution.
* **Tech Stack:**
  * 📊 **Microsoft Excel** – Core spreadsheet modeling and visualization.
  * 📈 **Pivot Tables & Charts** – Revenue breakdown by category, channel, and time.
  * 🎛️ **Slicers & Conditional Formatting** – Interactive drill-down and visual indicators.
  * 📁 **File Format** – `.xlsx` workbook and `.png` dashboard preview.
* **Data Source:** Structured sales dataset included inside `./Sales-Dashboard`.
* **Features / Highlights:**
  * **Business Problem:** Decision-makers need a fast, visual summary of overall sales health without manually filtering raw transaction logs.
  * **Goal of the Dashboard:** Highlight revenue drivers, seasonal patterns, and category performance in a single view.
  * **Walkthrough of Key Visuals:**
    * **Top-Level KPI Cards:** Total revenue, units sold, and average order metrics.
    * **Category & Trend Charts:** Visual distribution of sales across product lines and reporting periods.
  * **Business Impact & Insights:** Clarifies which product categories drive the bulk of revenue and where sales momentum is shifting.
* **Screenshots / Demos:**  
  ![Sales Dashboard](./Sales-Dashboard/dashboard.png)

---

## 4. Project-Management-Dashboard
**📋 Project Management & Delivery Dashboard**  
An operational Excel dashboard built to monitor project timelines, task completion status, and deliverable progress.

* **Short Description / Purpose:** Helps project managers and team leads track active tasks, monitor completion percentages, and identify bottlenecks across project phases.
* **Tech Stack:**
  * 📊 **Microsoft Excel** – Project tracking and visual reporting.
  * 🧮 **Dynamic Formulas (`COUNTIFS`, `SUMIFS`, `IF`)** – Automated task status counts and completion rates.
  * 🎨 **Conditional Formatting** – Status flags and progress bar visualizations.
  * 📁 **File Format** – `.xlsx` workbook and `.png` dashboard preview.
* **Data Source:** Project task and milestone tracking dataset stored inside `./Project-Management-Dashboard`.
* **Features / Highlights:**
  * **Business Problem:** Managing multiple tasks and deadlines in plain spreadsheets makes it easy to miss overdue items or resource bottlenecks.
  * **Goal of the Dashboard:** Provide an instant visual status check across all tasks, milestones, and owners.
  * **Walkthrough of Key Visuals:**
    * **Project Status KPIs:** Total tasks, completed tasks, in-progress items, and overdue counts.
    * **Progress & Timeline Visuals:** Completion breakdown by phase, priority, or owner.
  * **Business Impact & Insights:** Improves schedule visibility and helps teams prioritize at-risk deliverables before deadlines slip.
* **Screenshots / Demos:**  
  ![Project Management Dashboard](./Project-Management-Dashboard/dashboard.png)

---

## 5. Northwind-Traders-Monthly-Performance
**🌐 Northwind Traders Monthly Performance Dashboard**  
An analytical Excel dashboard built on the Northwind Traders dataset to evaluate monthly sales, orders, and operational performance.

* **Short Description / Purpose:** Explores monthly revenue trends, customer order activity, and product category performance for Northwind Traders.
* **Tech Stack:**
  * 📊 **Microsoft Excel** – Data analysis and dashboard visualization.
  * 📂 **Power Query / Data Modeling** – Combining and structuring relational order, customer, and product tables.
  * 📈 **Pivot Tables, Charts & Slicers** – Monthly trend analysis and interactive filtering.
  * 📁 **File Format** – `.xlsx` workbook and `.png` dashboard preview.
* **Data Source:** Northwind Traders relational order and sales dataset included inside `./Northwind-Traders-Monthly-Performance`.
* **Features / Highlights:**
  * **Business Problem:** Analyzing multi-table order records (customers, products, employees, shippers) requires consolidated reporting to spot monthly trends.
  * **Goal of the Dashboard:** Deliver a monthly performance overview highlighting order volume, top products, and customer demand patterns.
  * **Walkthrough of Key Visuals:**
    * **Monthly Performance KPIs:** Monthly revenue, order count, and average order value.
    * **Trend & Category Charts:** Month-over-month sales movement and top-performing product/customer rankings.
    * **Interactive Slicers:** Filter performance by month, category, or region.
  * **Business Impact & Insights:** Reveals seasonal ordering peaks, key revenue-generating products, and top customer segments.
* **Screenshots / Demos:**  
  ![Northwind Traders Monthly Performance](./Northwind-Traders-Monthly-Performance/dashboard.png)

---

## 6. IT-Expenditure-Dashboard
**💻 IT Expenditure & Budget Analysis Dashboard**  
A financial Excel dashboard designed to track IT department spending, compare actual expenses against budgets, and monitor cost categories.

* **Short Description / Purpose:** Enables IT and finance teams to monitor hardware, software, and operational IT costs and identify budget variances.
* **Tech Stack:**
  * 📊 **Microsoft Excel** – Financial variance modeling and dashboard design.
  * 📈 **Pivot Tables & Charts** – Cost breakdown by expense category, vendor, and period.
  * 🎨 **Conditional Formatting** – Over-budget and variance highlighting.
  * 📁 **File Format** – `.xlsx` workbook and `.png` dashboard preview.
* **Data Source:** IT departmental budget and expenditure dataset stored inside `./IT-Expenditure-Dashboard`.
* **Features / Highlights:**
  * **Business Problem:** Without clear variance tracking, IT expenses across multiple cost centers can exceed allocated budgets unnoticed.
  * **Goal of the Dashboard:** Provide clear visibility into planned vs. actual IT spend and highlight major cost drivers.
  * **Walkthrough of Key Visuals:**
    * **Budget & Spend KPIs:** Total budget, actual expenditure, remaining budget, and variance percentage.
    * **Category & Trend Breakdown:** Expense distribution across IT categories and monthly spend trends.
  * **Business Impact & Insights:** Supports tighter cost control, proactive budget reallocation, and vendor spend optimization.
* **Screenshots / Demos:**  
  ![IT Expenditure Dashboard](./IT-Expenditure-Dashboard/dashboard.png)

---

## 7. Daily-Sales-Dashboard
**📅 Daily Sales Monitoring Dashboard**  
An interactive Excel dashboard built to track day-to-day sales performance, daily order trends, and short-term revenue fluctuations.

* **Short Description / Purpose:** Provides operational teams with a granular daily view of revenue, order volume, and product performance.
* **Tech Stack:**
  * 📊 **Microsoft Excel** – Daily sales reporting and chart visualization.
  * 📈 **Pivot Tables, Charts & Slicers** – Day-level aggregation and interactive filtering.
  * 🧮 **Dynamic Excel Formulas** – Daily averages, peak-day comparisons, and KPI summaries.
  * 📁 **File Format** – `.xlsx` workbook and `.png` dashboard preview.
* **Data Source:** Daily sales transaction dataset included inside `./Daily-Sales-Dashboard`.
* **Features / Highlights:**
  * **Business Problem:** Monthly summaries hide day-to-day sales spikes, weekday vs. weekend patterns, and sudden drops in daily order volume.
  * **Goal of the Dashboard:** Give managers an easy-to-read daily pulse on sales momentum and category performance.
  * **Walkthrough of Key Visuals:**
    * **Daily KPI Cards:** Total sales, daily average revenue, and total orders.
    * **Daily Trend & Breakdown Charts:** Day-by-day revenue line/bar visuals and category splits.
  * **Business Impact & Insights:** Helps teams spot high-performing days, align staffing/inventory with demand, and react quickly to daily dips.
* **Screenshots / Demos:**  
  ![Daily Sales Dashboard](./Daily-Sales-Dashboard/dashboard.png)

---

## 8. Macros-Order-Form
**⚙️ Automated VBA Macros Order Form**  
An automated Excel order-entry application built using VBA macros to streamline data capture and order logging.

* **Short Description / Purpose:** Simplifies order entry by providing an interactive form interface that validates inputs and automatically records transactions into a structured log.
* **Tech Stack:**
  * 📊 **Microsoft Excel & VBA Macros** – Automated form submission, clearing, and record transfer.
  * 🛡️ **Data Validation & Form Controls** – Drop-down selections and clickable action buttons.
  * 📁 **File Format** – Macro-enabled workbook (`.xlsm` / `.xlsx`) and `.png` preview inside `./Macros-Order-Form`.
* **Data Source:** Internal order entry form and automated order log worksheet inside `./Macros-Order-Form`.
* **Features / Highlights:**
  * **Business Problem:** Manual copy-pasting of order details into master logs is slow and prone to human data-entry errors.
  * **Goal of the Tool:** Automate repetitive order recording with one-click macro execution and standardized input fields.
  * **Walkthrough of Key Features:**
    * **Interactive Order Form:** Structured fields for customer, product, quantity, and pricing details.
    * **Macro Action Buttons:** One-click submission to append records to the database sheet and reset the form.
  * **Business Impact & Insights:** Reduces manual entry time and improves data consistency across order records.
* **Screenshots / Demos:**  
  ![Macros Order Form](./Macros-Order-Form/dashboard.png)

---

## 9. Tracker
**✅ Operational & Activity Tracker**  
A structured Excel tracking workbook designed to log activities, monitor statuses, and summarize progress metrics.

* **Short Description / Purpose:** Provides a clean, standardized framework for tracking ongoing items, statuses, and summary counts in Excel.
* **Tech Stack:**
  * 📊 **Microsoft Excel** – Structured table tracking and summary reporting.
  * 🎨 **Conditional Formatting & Data Validation** – Standardized status dropdowns and color-coded visual cues.
  * 🧮 **Summary Formulas (`COUNTIF`, `COUNTA`, `IF`)** – Real-time status totals.
  * 📁 **File Format** – `.xlsx` workbook and `.png` preview inside `./Tracker`.
* **Data Source:** Structured tracking log included inside `./Tracker`.
* **Features / Highlights:**
  * **Business Problem:** Unstructured tracking lists make it difficult to see overall completion status at a glance.
  * **Goal of the Tool:** Centralize status updates with automated summary counters and clear visual indicators.
* **Screenshots / Demos:**  
  ![Tracker](./Tracker/dashboard.png)

---

## 10–13. Core Excel Skill & ETL Practice Modules
Targeted hands-on workbooks demonstrating essential data preparation, financial modeling, logical formulas, and visual formatting techniques in Excel:

* **10. Power Query (`./Power-Query`)**
  * **Purpose:** Data extraction, cleaning, reshaping, unpivoting, and merging raw datasets into analysis-ready tables.
  * **Tools:** Excel Power Query (M language transformations), structured tables.
* **11. Financial Function Practice (`./Financial-Function-Practice`)**
  * **Purpose:** Financial calculations including loan schedules, payment modeling, present/future value, and cash-flow analysis.
  * **Tools:** Excel Financial Functions (`PMT`, `PV`, `FV`, `NPER`, `RATE`).
* **12. IF Practice (`./IF-Practice`)**
  * **Purpose:** Rule-based data classification, tiered calculations, and multi-condition business logic.
  * **Tools:** `IF`, nested `IF`, `IFS`, `AND`, `OR`.
* **13. Conditional Formatting (`./Conditional-Formatting`)**
  * **Purpose:** Dynamic visual highlighting of KPI thresholds, variances, top/bottom values, and rule-based alerts.
  * **Tools:** Custom formula-based Conditional Formatting rules, color scales, icon sets, and data bars.
