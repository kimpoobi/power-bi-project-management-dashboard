# power-bi-project-management-dashboard
Interactive Power BI dashboard for project performance, task delays, risk assessment, resource utilization and timeline analysis using DAX and Power Query.

# Project Management Analytics Dashboard | Power BI

**Power BI · DAX · Power Query · Excel · Data Modeling · Business Intelligence**

An interactive project management dashboard developed to monitor portfolio performance, task delays, project risks, resource utilization and project timelines. The report brings monthly task snapshots and master data together to support reporting as of a selected month-end.

## Dataset overview

![Dataset overview: 30 projects, 1,500 tasks in the task master, 10,807 monthly task records, 150 milestones, 39 DAX measures and 8 visible model tables. Reporting period: January–December 2025.]

| Projects | Tasks | Monthly records |
| :---: | :---: | :---: |
| **30** | **1,500** | **10,807** |
| **Milestones** | **DAX measures** | **Model tables** |
| **150** | **39** | **8** |

- **Master data:** projects, tasks, milestones and delay reasons.
- **Monthly updates:** 12 Excel files from January through December 2025.
- **Model grain:** each monthly task record represents a task's status and effort at a reporting snapshot. Multiple snapshots may belong to the same task; 10,807 is a record count, not a count of distinct tasks.

## Business objectives

- Monitor active projects and their priority levels.
- Track overdue tasks, blocked tasks and month-over-month changes.
- Identify high-risk projects and overdue critical milestones.
- Compare actual and estimated effort to identify overruns.
- Analyze departmental workload and resource utilization.
- Visualize project progress, schedule variance and timelines.

## Technical implementation

1. Combined monthly Excel files with Power Query and performed data cleaning, type conversion, joins and custom-column calculations.
2. Built fact and dimension tables and established relationships for project, task, date and delay-reason analysis.
3. Created a calendar and a separate reporting-month selector to support historical reporting.
4. Developed 39 DAX measures for dynamic KPIs and comparisons, using functions such as `CALCULATE`, `FILTER`, `REMOVEFILTERS`, `EOMONTH`, `SELECTEDVALUE`, `SWITCH` and `SUMX`.
5. Implemented conditional formatting, dynamic monthly trends and a Gantt-style project timeline.

## Dashboard pages

| Page | Purpose |
| --- | --- |
| **Project Overview** | Active projects, overdue and blocked tasks, risk levels, departmental workload and monthly trends |
| **Delay Analysis** | Critical milestones, delay reasons and estimated versus actual effort |
| **Project Timeline** | Project status, Gantt-style progress bars, schedule variance and completion dates |

<!-- OPTIONAL: Add the actual dashboard screenshots to a Screenshots folder.
     After uploading them, remove this comment and uncomment these lines:
     ### Project Overview
     ![Project Overview](Screenshots/Project_Overview.png)
     ### Delay Analysis
     ![Delay Analysis](Screenshots/Delay_Analysis.png)
     ### Project Timeline
     ![Project Timeline](Screenshots/Project_Timeline.png)
     ### Data Model
     ![Data Model](Screenshots/Data_Model.png)
-->

## Key business insights

### 1. Overdue and blocked tasks

![April 2025: 103 overdue tasks and 24 blocked tasks. May 2025: 85 overdue tasks and 37 blocked tasks. Overdue tasks decreased by 18; blocked tasks increased by 13.](assets/task-status-comparison.png)

Overdue tasks decreased from 103 to 85 (18 fewer) between April and May, while blocked tasks increased from 24 to 37 (13 more). This shows why both indicators should be tracked separately: fewer overdue tasks do not necessarily mean fewer blockers.

### 2. December reporting snapshot

![At December 2025 month-end, 15 projects were active, 44 tasks were overdue, 25 were blocked and 16 were both overdue and blocked. Estimated effort was 70,456 hours and recorded actual effort was approximately 80,389 hours, a difference of about 9,933 hours.](assets/december-snapshot.png)

- **Project health:** 15 active projects remained at the December reporting cutoff.
- **Task risk:** 16 of the 44 overdue tasks were also blocked; overdue and blocked counts overlap and should not simply be added together.
- **Effort variance:** cumulative recorded effort exceeded estimates by approximately 9,933 hours, or 14.1% of estimated effort. The comparison uses the task population observed at that reporting cutoff.

These figures are static examples from the dataset with all projects and departments included. Explore other periods and filters in the interactive Power BI report.

## Skills demonstrated

- Business requirement analysis and KPI definition
- Excel data ingestion and Power Query transformations
- Fact and dimension modeling and relationship design
- DAX measure development and filter context
- Calendar tables, reporting dates and month-over-month analysis
- Conditional formatting and data visualization
- Project performance and risk analysis

## How to use the Power BI report

1. Clone or download the repository.
2. Open the included `.pbix` report in Power BI Desktop.
3. Use the **Year-Month** slicer to change the reporting cutoff and explore the three report pages.
4. If refreshing from the Excel source files, update the original source paths in Power BI's data source settings or Power Query, as necessary.

## Attribution

This is a guided learning and portfolio project based on a project management dashboard tutorial. I assembled and explored the data model, DAX measures, transformations and report visuals as part of learning Power BI.

<!-- Add the original tutorial title, creator and URL, plus the dataset source and reuse terms, here before making the repository public. -->
