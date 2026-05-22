# Consumer Complaint Analysis — Excel Reporting & Dashboard

## Overview

End-to-end data cleaning, analysis, and dashboard project built in Microsoft Excel on a dataset of **14,000 US financial complaints** spanning **4 years (2013–2016)**, **1,050 companies**, and **12 financial product categories**.

The project replicates a real-world recurring reporting workflow — from raw messy data through to clean, client-ready summary reports and a dynamic KPI dashboard.

---

## Key Findings

| Metric | Value |
|--------|-------|
| Total complaints analysed | 14,000 records |
| Timely response compliance | 98.4% |
| Consumer dispute rate | 22.4% |
| Average resolution time | 2 days |
| Unmapped state records identified | 157 records (1.1% of dataset) |
| Submission channels tracked | 6 (Web, Email, Phone, Postal mail, Fax, Referral) |

---

## What This Project Covers

### 1. Data Cleaning & Preprocessing
- Resolved date formatting issues where date columns were stored as Excel serial numbers
- Mapped US state codes to full state names using VLOOKUP against a reference table
- Identified and documented 157 unmapped records with root-cause analysis
- Standardised inconsistent text fields across company names and product categories

### 2. Analysis Tasks (Task 1–5)
- Complaint volume by company, product, and submission channel
- Timely response rate analysis by company and product type
- Consumer dispute rate breakdown across categories
- Year-over-year complaint trend analysis (2013–2016)
- Resolution time calculation and distribution

### 3. Reporting (Report Sheets)
- Company-level summary reports aggregating complaint volumes, response rates, and dispute rates
- Standardised Excel templates replicating a client-ready recurring reporting output
- Structured for direct handoff to stakeholders without further formatting

### 4. KPI Dashboard
- Dynamic dashboard tracking total complaints, YoY change, timely response rate, and average resolution time
- Product and channel proportion breakdowns across all 6 submission channels
- Monthly trend charts updated automatically from a single source file
- Built using Pivot Tables, slicers, and named ranges for full automation

---

## Skills Demonstrated

`Advanced Excel` `Pivot Tables` `VLOOKUP / Lookup Functions` `Data Validation`
`Data Cleaning & Preprocessing` `Date Formatting` `KPI Dashboard Design`
`Stakeholder Reporting` `Data Automation` `Exploratory Data Analysis`

---

## File Structure

| Sheet | Description |
|-------|-------------|
| `Consumer_Complaints` | Raw dataset — 14,000 records, 10 columns |
| `State_Code_Name` | Reference table for state code mapping |
| `Task 1–5` | Working sheets for each analysis task |
| `Report_Task1–5` | Clean, formatted stakeholder report outputs |
| `PV Tables` | Pivot table summaries used across reports |
| `Data` | Supporting data layer for dashboard calculations |

---

## Tools Used

- Microsoft Excel (Advanced)
- Pivot Tables & Pivot Charts
- VLOOKUP, IF, COUNTIFS, AVERAGEIFS
- Data Validation & Conditional Formatting
- Named Ranges & Dynamic References

---

## Dataset

US Consumer Financial Protection Bureau (CFPB) complaints dataset.
Records span January 2013 – September 2016 across 1,050 financial companies.
