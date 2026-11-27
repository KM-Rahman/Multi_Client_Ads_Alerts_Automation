# Multi-Client Ads Alert Automation

An integrated Excel reporting system designed to automate the preparation of eight advertising-alert reports from a single source dataset using Excel, Power Query, PivotTables and VBA.

## Project Overview

This project transforms a fragmented, repetitive advertising-monitoring reporting workflow into a consolidated, refresh-driven Excel system.

The original process involved preparing eight separate advertising alerts through repeated manual data preparation, cleanup, filtering and reporting activities. The redesigned solution consolidates the workflow into a single Excel workbook, with standardized data preparation, alert-specific outputs, PivotTable summaries and a navigable user interface.

The system was designed to reduce repetitive work, improve consistency and simplify the daily reporting process.

## Project Objectives

- Consolidate eight advertising-alert reporting workflows into a single Excel workbook.
- Standardize data preparation and transformation across alert outputs.
- Reduce repetitive manual processing.
- Integrate processed data and PivotTable summaries into a consistent reporting structure.
- Provide a user-friendly interface for navigation and workbook refresh.
- Measure the efficiency improvement achieved through automation.

## Solution Architecture

The solution consists of three principal layers:

### 1. Source Layer

A common structured dataset serves as the source for all eight alert outputs. A 30,342-row dummy dataset was used for workbook validation.

### 2. Processing Layer

Power Query handles standardized data preparation and alert-specific processing. The workbook integrates a refresh mechanism to orchestrate the processing operations.

### 3. Reporting Layer

Each alert output presents its processed records alongside a PivotTable summary within the integrated workbook interface.

## Automation Workflow

The workbook provides a guided reporting workflow:

1. Access the workbook through the Home page.
2. Initiate the refresh process using the workbook's refresh control.
3. Allow the integrated data-preparation and refresh operations to process the source data.
4. Access the eight alert-specific outputs.
5. Review the processed records and PivotTable summaries through the workbook's navigation interface.

The workbook incorporates branded navigation controls, linked worksheet sections and a centralized Home page to simplify interaction.

## Technology Stack

- **Microsoft Excel** — Integrated reporting interface and workbook environment.
- **Power Query (M)** — Data preparation, transformations and alert-specific processing.
- **VBA** — Refresh orchestration through a user-facing control.
- **PivotTables** — Structured reporting summaries.

## Performance Results

The automation was evaluated across three daily-file processing tests.

| Test | Rows Processed | Manual Processing | Automated Processing | Time Reduction |
|---|---:|---:|---:|---:|
| Test 1 | 36,201 | 33.21 min | 1.06 min | 96.81% |
| Test 2 | 29,444 | 29.91 min | 55.83 sec | 96.89% |
| Test 3 | 27,532 | 27.54 min | 59.16 sec | 96.42% |

### Combined Results

| Metric | Result |
|---|---:|
| Average manual processing time | 30.22 minutes |
| Average automated processing time | 59.53 seconds |
| Combined processing-time reduction | 96.72% |

The combined reduction compares the total recorded manual processing time against the total automated processing time across the three tests.

## Repository Structure

```text
Multi_Client_Ads_Alerts_Automation/
│
├── Alert_Alert_Automation.xlsx
│
├── power-query/
│   ├── brevane.m
│   ├── lornex.m
│   ├── mfs-dfs.m
│   ├── mpo.m
│   ├── oral-care.m
│   ├── tea.m
│   ├── ulyik.m
│   └── xantora.m
│
├── vba/
│   └── Refresh_All.bas
│
├── screenshots/
│   ├── output-preview1.png
│   ├── output-preview2.png
│   ├── output-preview3.png
│   └── output-preview4.png
│
└── README.md
```

### Repository Contents

- **Alert_Alert_Automation.xlsx** — The integrated Excel automation workbook.
- **power-query/** — Client-specific Power Query M scripts.
- **vba/Refresh_All.bas** — VBA refresh automation module.
- **screenshots/** — Visual previews of the workbook interface and reporting outputs.
- **README.md** — Project documentation.

## Output Preview

The screenshots below demonstrate the workbook interface, consolidated data and customized reporting views.

### 1. Home Page

The central navigation page provides access to the All Data sheet, the eight alert areas and the workbook refresh control.

![Home Page](screenshots/output-preview1.png)

### 2. All Data

The consolidated source-data view within the workbook.

![All Data](screenshots/output-preview2.png)

### 3. Alert Data View

A customized alert-specific reporting sheet displaying prepared records and navigation controls.

![Alert Data View](screenshots/output-preview3.png)

### 4. PivotTable / Data View

A structured reporting view with data organization and navigation between report sections.

![PivotTable View](screenshots/output-preview4.png)

## Confidentiality Note

This repository is intended for portfolio demonstration purposes.

The workbook examples use fictionalized names and dummy data. Detailed alert-specific business rules, filtering criteria, transformation logic, formulas, and implementation instructions are intentionally not disclosed.

The project demonstrates the workflow design, automation architecture, reporting capabilities, interface design and measured performance improvements without exposing the underlying implementation details.

---

**Project by Kazi Mahfujur Rahman**  
Data Analyst | Reporting & BI | Workflow Automation
