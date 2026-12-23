# Data Dictionary

Schema reference for the Project Management Analytics Dashboard: 8 visible model tables, 63 business/support columns and 39 DAX measures. The reporting dataset covers January–December 2025.

Related documentation: [DAX measures](DAX_Measures.md) · [Power Query transformations](Power_Query_Transformations.md).

## Table inventory

| Table | Rows | Source / role | Grain | Key |
| --- | --- | --- | --- | --- |
| `Dim_Project` | 30 | Project master | One row per project | `Project_ID` |
| `Dim_Task` | 1,500 | Task master | One row per task | `Task_ID` |
| `Fact_Task` | 10,807 | Monthly updates | One task per reporting snapshot | `Task_ID + Snapshot_Date` |
| `Fact_Milestone` | 150 | Milestone master | One row per milestone | `Milestone_ID` |
| `Dim_Delay-Reason` | 8 | Delay reason master | One row per delay reason | `Delay_Reason_ID` |
| `Dim_Date` | 365 | DAX calendar | One row per calendar day | `Date` |
| `Dim_Reporting_Month` | 12 | DAX month selector | One row per reporting month-end | `Reporting_date` |
| `Metrics` | 1 | DAX measure table | Placeholder row; 39 measures | Not applicable |

**Grain note:** The 10,807 task snapshots represent 1,432 distinct observed task IDs, not 10,807 distinct tasks. The task master contains 1,500 tasks. There are no duplicate Task_ID + Snapshot_Date pairs in the imported snapshot data.

## Relationships

| One-side column (filter source) | Many-side column | Cardinality | Filter behavior |
| --- | --- | --- | --- |
| `Dim_Project[Project_ID]` | `Dim_Task[Project_ID]` | 1 → many | Active; single direction |
| `Dim_Task[Task_ID]` | `Fact_Task[Task_ID]` | 1 → many | Active; single direction |
| `Dim_Project[Project_ID]` | `Fact_Milestone[Project_ID]` | 1 → many | Active; single direction |
| `Dim_Date[Date]` | `Fact_Task[Snapshot_Date]` | 1 → many | Active; single direction |
| `Dim_Delay-Reason[Delay_Reason_ID]` | `Fact_Task[Delay_Reason_ID]` | 1 → many | Active; single direction |

`Dim_Project` filters task snapshots indirectly through `Dim_Task` and filters milestones directly. The date calendar filters snapshot dates. The reporting-month selector has no relationship to fact tables; measures explicitly retrieve and apply its month-end date. The Metrics table is also disconnected.

## Column definitions

Date fields are shown by their business meaning; data types distinguish text, date, whole number, decimal and Boolean. Source fields originate in the Excel files, merged fields are retrieved during Power Query joins, M fields are refresh-time calculations, and DAX table/column fields belong to the semantic model.

### Dim_Project

Imported from Project_Master.xlsx. A project is the parent of multiple tasks and milestones.

| Column | Data type / origin | Definition and analytical use |
| --- | --- | --- |
| `Project_ID` | Text; source | Unique project key; links tasks and milestones. |
| `Project_Name` | Text; source | Human-readable name for tables and slicers. |
| `Project_Type` | Text; source | Classification of project type. |
| `Department` | Text; source | Responsible department; chart, slicer and grouping. |
| `Project_Manager` | Text; source | Person responsible for project oversight. |
| `Client_Name` | Text; source | Client associated with the project. |
| `Project_Start_Date` | Date; source | Whether project has started; Gantt start. |
| `Planned_End_Date` | Date; source | Baseline deadline; Gantt duration, deadline risk, schedule variance. |
| `Actual_End_Date` | Date; source | Recorded completion; blank means no recorded completion. |

### Dim_Task

Imported from Task_Master.xlsx; one row per task. Priority and estimated effort must come from the task master, not repeated snapshot totals.

| Column | Data type / origin | Definition and analytical use |
| --- | --- | --- |
| `Task_ID` | Text; source | Unique task key; links to Fact_Task. |
| `Project_ID` | Text; source | Parent project key; propagates department and project filters. |
| `Task_Name` | Text; source | Task description for identification. |
| `Task_Category` | Text; source | Detailed type of work (e.g., Planning). |
| `Assigned_To` | Text; source | Person assigned to the task. |
| `Priority` | Text; source | Critical, High, Medium or Low; priority KPIs. |
| `Task_Created_Date` | Date; source | Task creation date. |
| `Planned_Start_Date` | Date; source | Planned start of the task. |
| `Planned_End_Date` | Date; source | Baseline due date; overdue and delays. |
| `Estimated_Effort_Hours` | Whole number; source | Planned hours per task; effort variance and progress weight. |
| `Activity_Group` | Text; DAX column | Consolidates detailed work categories for workload chart. |

### Fact_Task

Imported by combining files from the Monthly_Task_Updates folder. A row represents one task at one snapshot month-end. The same task can appear in multiple months; the file has no duplicate Task_ID + Snapshot_Date pairs.

| Column | Data type / origin | Definition and analytical use |
| --- | --- | --- |
| `Task_ID` | Text; source | Task identifier; distinct-count KPIs and join. |
| `Snapshot_Date` | Date; source | As-of month-end observation; separates historical states. |
| `Task_Status` | Text; source | Completed, Blocked, In Progress or Not Started at that date. |
| `Progress_Pct` | Decimal; transformed | Progress as 0–1 (e.g., 0.75 = 75%). |
| `Actual_Completion_Date` | Date; source | Actual task completion date, when recorded. |
| `Delay_Reason_ID` | Text; source | Connects task to delay reason classification. |
| `Actual_Effort_Hours_To_Date` | Decimal; source | Cumulative actual effort at this snapshot, in hours. |
| `Project_ID` | Text; merged | Parent project, copied from Dim_Task. |
| `Priority` | Text; merged | Task priority copied from Dim_Task. |
| `Planned_Start_Date` | Date; merged | Baseline task start, copied from Dim_Task. |
| `Planned_End_Date` | Date; merged | Baseline due date, copied from Dim_Task. |
| `Estimated_Effort_Hours` | Whole number; merged | Task estimate, copied from Dim_Task. |
| `Is_Overdue` | Whole number; M | 1 when unfinished and due date is past, otherwise 0. |
| `Day_Overdue` | Whole number; M | Calendar days overdue for currently overdue tasks. |
| `Completion_Delays_Date` | Whole number; M | Days task finished late; despite name, not a date. |
| `Effort_Variance_Hours` | Decimal; M | Cumulative actual hours minus estimated hours. |
| `Previous_Effort_Hours` | Decimal; merged | Previous month’s cumulative actual hours for same task. |
| `Monthly_Effort_Hours` | Decimal; M | Incremental hours during snapshot month. |

### Fact_Milestone

Imported from Milestone_Master.xlsx. A milestone is a major deliverable or approval event; it is not the same as a task or a snapshot.

| Column | Data type / origin | Definition and analytical use |
| --- | --- | --- |
| `Milestone_ID` | Text; source | Unique milestone identifier. |
| `Project_ID` | Text; source | Parent project key, connecting to Dim_Project. |
| `Milestone_Name` | Text; source | Name of the event or deliverable. |
| `Milestone_Type` | Text; source | Classification of milestone. |
| `Planned_Date` | Date; source | Expected completion deadline. |
| `Actual_Completion_Date` | Date; source | Completion date; blank if no recorded completion. |
| `Is_Critical` | Boolean; source | True for a critical delivery milestone. |

### Dim_Delay-Reason

Imported from Delay_Reason_Master.xlsx. The key maps detailed reasons to readable categories and owner groups.

| Column | Data type / origin | Definition and analytical use |
| --- | --- | --- |
| `Delay_Reason_ID` | Text; source | Unique reason key; filters matching Fact_Task rows. |
| `Delay_Category` | Text; source | Reason group used in the overdue task bar chart. |
| `Delay_Description` | Text; source | Detailed reason description. |
| `Responsible_Group` | Text; source | Team/group associated with the reason. |

### Dim_Date

DAX-generated 2025 calendar. It contains every day including those without task snapshots, providing a continuous timeline.

| Column | Data type / origin | Definition and analytical use |
| --- | --- | --- |
| `Date` | Date; DAX table | Unique continuous calendar date; fact relationship. |
| `Year` | Whole number; DAX table | Calendar year. |
| `Month Number` | Whole number; DAX table | Month 1–12; useful for chronological sorting. |
| `Month` | Text; DAX table | Abbreviated month for chart labels. |
| `Month Full` | Text; DAX table | Full month name for display. |
| `Year Month` | Text; DAX table | YYYY-MM year/month identifier. |
| `Quarter` | Text; DAX table | Q1–Q4 for quarterly summaries. |
| `Month End` | Date; DAX table | Last day of each row’s month. |

### Dim_Reporting_Month

DAX-generated from Dim_Date by keeping month-end rows. Provides a disconnected reporting cutoff without directly restricting the fact table.

| Column | Data type / origin | Definition and analytical use |
| --- | --- | --- |
| `Reporting_date` | Date; DAX table | Month-end reference date retrieved by SELECTEDVALUE. |
| `Year` | Whole number; DAX table | Copied calendar year. |
| `Month` | Text; DAX table | Copied abbreviated month. |
| `Month_no` | Whole number; DAX table | Copied month number for sort. |
| `Year-Month` | Text; DAX table | Copied YYYY-MM label used in report slicers. |

### Metrics

A one-row DAX calculated table used to organize measures. It does not record business transactions.

| Column | Data type / origin | Definition and analytical use |
| --- | --- | --- |
| `Column` | Whole number; placeholder | Blank created by ROW; not a KPI input. |

## DAX calculated objects

### Dim_Date

A daily calendar for 2025 supports chronological chart axes, labels, sorting and month-end calculations. Extend the date range for later snapshots.
```dax
Dim_Date =
ADDCOLUMNS(
    CALENDAR(
        DATE(2025, 1,1),
        DATE(2025, 12, 31)
    ),
    "Year", YEAR([Date]),
    "Month Number", MONTH([Date]),
    "Month", FORMAT([Date], "MMM"),
    "Month Full", FORMAT([Date], "MMMM"),
    "Year Month", FORMAT([Date], "YYYY-MM"),
    "Quarter", "Q" & QUARTER([Date]),
    "Month End", EOMONTH([Date], 0)
)
```

### Dim_Reporting_Month

Keeps only dates equal to their month end; the reporting slicer uses Year-Month. Its disconnected design allows historical charts to retain earlier months.
```dax
Dim_Reporting_Month =
SELECTCOLUMNS(
    FILTER(
        Dim_Date,
        Dim_Date[Date] = Dim_Date[Month End]
    ),
    "Reporting_date",Dim_Date[Date],
    "Year", Dim_Date[Year],
    "Month",Dim_Date[Month],
    "Month_no", Dim_Date[Month Number],
    "Year-Month", Dim_Date[Year Month]
)
```

### Metrics

Measure-holder table; the blank placeholder is not a business metric.
```dax
Metrics = Row("Column", BLANK())
```

### Dim_Task[Activity_Group]

Groups detailed task categories into a stable set of activity labels used as the workload-chart legend.
```dax
Activity_Group =
SWITCH(
    TRUE(),
    Dim_task[Task_Category] IN
    {"Planning", "Documentation"},
    "Planning & Documentation",
    Dim_task[Task_Category] IN
    {"Design", "Development"},
    "Design & Build",
    Dim_task[Task_Category] IN
    {"Integration", "Deploy", "Deployment"},
    "Integration & Deployement",
    Dim_task[Task_Category] IN
    {"Testing", "UAT"},
    "Testing & Validation",
    "Other"
)
```

## Model conventions and data quality

- The semantic model also contains 15 hidden system-generated auto-date tables (one date template and 14 local date tables); these are not additional business tables. Their internal columns are excluded from the 63-column count.
- Project and task IDs are keys; task snapshots repeat over time and should be filtered to a single snapshot for cumulative measures.
- Missing actual completion dates indicate no recorded completion. Historical status is evaluated against the selected reporting date.
- Progress_Pct is a 0–1 decimal fraction after Power Query conversion. Estimated and actual effort are measured in hours; delay fields are measured in calendar days.
- Completion_Delays_Date stores a duration in days despite its name. Activity_Group is a DAX calculated column, not an M custom column.
- Validate source key uniqueness, consistent month-end snapshots and valid planned dates before refresh.
