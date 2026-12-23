# Power Query Transformations

Technical reference for the Excel ingestion and refresh-time preparation used by the Project Management Analytics Dashboard. The model combines four master workbooks and twelve monthly task-update workbooks into five Power Query-backed tables, with additional DAX-generated date and measure tables.

Related documentation: [Data dictionary](Data_Dictionary.md) · [DAX measures](DAX_Measures.md).

## Input sources

| File or folder | Loaded query | Purpose |
| --- | --- | --- |
| Master_Data/Project_Master.xlsx | Dim_Project | Project attributes and schedule baseline |
| Master_Data/Task_Master.xlsx | Dim_Task | Task metadata, priority, task dates and estimated effort |
| Master_Data/Milestone_Master.xlsx | Fact_Milestone | Milestone deadlines and actual completion |
| Master_Data/Delay_Reason_Master.xlsx | Dim_Delay-Reason | Delay classification and responsibility |
| Monthly_Task_Updates/2025_01_Tasks.xlsx through 2025_12_Tasks.xlsx | Fact_Task | Monthly task status, progress and cumulative effort |

## Transformation pipeline

1. Load each master workbook, select its worksheet, promote headers and assign data types.
2. Enumerate the monthly files with Folder.Files, exclude hidden files, apply the combine-files transform function, expand rows and assign consistent data types.
3. Convert source progress from whole-number percentage points to a 0–1 fraction.
4. Left-join task master fields by Task_ID to make planned dates, estimate, priority and project key available at snapshot grain.
5. Compute overdue flag, days overdue, completed-task lateness and cumulative effort variance.
6. Join prior-month cumulative task effort using Task_ID and aligned month-end date, derive incremental effort, then remove the temporary Source.Name column.

## Custom columns and joins

| Output field | Inputs / calculation | Business purpose |
| --- | --- | --- |
| Progress_Pct | Progress_Pct ÷ 100; set Percentage.Type | Convert 75 to 0.75 for weighted completion. |
| Project_ID, Priority, Planned_Start_Date, Planned_End_Date, Estimated_Effort_Hours | Left join Dim_Task on Task_ID; expand five columns | Enrich task snapshots without dropping unmatched rows. |
| Is_Overdue | 1 if planned end < snapshot date and Task_Status is not Completed; otherwise 0 | Identify current overdue tasks. |
| Day_Overdue | Snapshot_Date minus Planned_End_Date in days when Is_Overdue = 1; otherwise 0 | Measure the size of current delay. |
| Completion_Delays_Date | Days from planned end to recorded actual completion when completed late; otherwise 0 | Separate completed-late tasks from open overdue work. |
| Effort_Variance_Hours | Actual_Effort_Hours_To_Date minus Estimated_Effort_Hours | Identify cumulative effort overruns at snapshot level. |
| Previous_Effort_Hours | Previous month cumulative hours for same Task_ID, via left join | Provide the preceding observation for monthly effort. |
| Monthly_Effort_Hours | Actual_Effort_Hours_To_Date minus Previous_Effort_Hours; use 0 if prior value is null | Measure incremental hours rather than double-count cumulative totals. |

## Previous-month effort logic

The fact query references a helper query named `Previous_Month_Effort_Hours`. Its output includes Task_ID, Next_Snapshot_Date and Previous_Effort_Hours. Conceptually, the helper shifts an earlier snapshot to the following month-end and renames its cumulative effort field. The fact query then joins the shifted key on Task_ID and Snapshot_Date.

The following M expression illustrates the month-end shift; the helper’s full definition is not among the extracted loaded table partitions.

```powerquery
Date.EndOfMonth(Date.AddMonths([Snapshot_Date], 1))
```

| Task snapshot | Actual effort to date (h) | Previous effort (h) | Monthly effort (h) |
| --- | --- | --- | --- |
| 31 Jan | 20 | null | 20 |
| 28 Feb | 35 | 20 | 15 |
| 31 Mar | 50 | 35 | 15 |

Monthly increments sum to 50 hours; cumulative snapshots sum to 105 hours and must not be aggregated across periods. If an existing task is missing an intervening snapshot, the null-to-zero rule can overstate that month’s increment.

## Saved M query definitions

The following five loaded query expressions are reproduced from the model. Local absolute source paths have been replaced with a neutral `C:\Data\Project_Management_Dataset` root for portability and privacy. Replace this root with the actual local dataset location; the folder-combine helper function, sample file and prior-effort query are dependencies already defined in the PBIX. The listings are a reference, not a self-contained refresh script.

### Dim_Project

```powerquery
let
  Source = Excel.Workbook(File.Contents("C:\Data\Project_Management_Dataset\Master_Data\Project_Master.xlsx"), null, true),
  #"Navigation 1" = Source{[Item = "Project_Master", Kind = "Sheet"]}[Data],
  #"Promoted headers" = Table.PromoteHeaders(#"Navigation 1", [PromoteAllScalars = true]),
  #"Changed column type" = Table.TransformColumnTypes(#"Promoted headers", {{"Project_ID", type text}, {"Project_Name", type text}, {"Project_Type", type text}, {"Department", type text}, {"Project_Manager", type text}, {"Client_Name", type text}, {"Project_Start_Date", type date}, {"Planned_End_Date", type date}, {"Actual_End_Date", type date}}, "en-US")
in
  #"Changed column type"
```

### Dim_Task

```powerquery
let
  Source = Excel.Workbook(File.Contents("C:\Data\Project_Management_Dataset\Master_Data\Task_Master.xlsx"), null, true),
  #"Navigation 1" = Source{[Item = "Task_Master", Kind = "Sheet"]}[Data],
  #"Promoted headers" = Table.PromoteHeaders(#"Navigation 1", [PromoteAllScalars = true]),
  #"Changed column type" = Table.TransformColumnTypes(#"Promoted headers", {{"Task_ID", type text}, {"Project_ID", type text}, {"Task_Name", type text}, {"Task_Category", type text}, {"Assigned_To", type text}, {"Priority", type text}, {"Task_Created_Date", type date}, {"Planned_Start_Date", type date}, {"Planned_End_Date", type date}, {"Estimated_Effort_Hours", Int64.Type}}, "en-US")
in
  #"Changed column type"
```

### Fact_Milestone

```powerquery
let
  Source = Excel.Workbook(File.Contents("C:\Data\Project_Management_Dataset\Master_Data\Milestone_Master.xlsx"), null, true),
  #"Navigation 1" = Source{[Item = "Milestone_Master", Kind = "Sheet"]}[Data],
  #"Promoted headers" = Table.PromoteHeaders(#"Navigation 1", [PromoteAllScalars = true]),
  #"Changed column type" = Table.TransformColumnTypes(#"Promoted headers", {{"Milestone_ID", type text}, {"Project_ID", type text}, {"Milestone_Name", type text}, {"Milestone_Type", type text}, {"Planned_Date", type date}, {"Actual_Completion_Date", type date}, {"Is_Critical", type logical}}, "en-US")
in
  #"Changed column type"
```

### Dim_Delay-Reason

```powerquery
let
  Source = Excel.Workbook(File.Contents("C:\Data\Project_Management_Dataset\Master_Data\Delay_Reason_Master.xlsx"), null, true),
  #"Navigation 1" = Source{[Item = "Delay_Reason_Master", Kind = "Sheet"]}[Data],
  #"Changed column type" = Table.TransformColumnTypes(#"Navigation 1", {{"Column1", type text}, {"Column2", type text}, {"Column3", type text}, {"Column4", type text}}, "en-US"),
  #"Promoted headers" = Table.PromoteHeaders(#"Changed column type", [PromoteAllScalars = true])
in
  #"Promoted headers"
```

### Fact_Task

```powerquery
let
  Source = Folder.Files("C:\Data\Project_Management_Dataset\Monthly_Task_Updates"),
  #"Filtered hidden files" = Table.SelectRows(Source, each [Attributes]?[Hidden]? <> true),
  #"Added custom" = let
    rootPath = Text.TrimEnd(Value.Metadata(Value.Type(#"Filtered hidden files"))[FileSystemTable.RootPath]?, "\"),
    combinePaths = (path1, path2) => Text.Combine({Text.TrimEnd(path1, "\"), path2}, "\"),
    getRelativePath = (path, relativeTo) => Text.Middle(path, Text.Length(relativeTo) + 1)
in
    Table.AddColumn(#"Filtered hidden files", "Relative Path", each getRelativePath(combinePaths([Folder Path], [Name]), rootPath), type text),
  #"Invoke custom function" = Table.AddColumn(#"Added custom", "Transform file", each #"Transform file"([Content])),
  #"Renamed columns" = Table.RenameColumns(#"Invoke custom function", {{"Relative Path", "Source.Name"}}),
  #"Removed other columns" = Table.SelectColumns(#"Renamed columns", {"Source.Name", "Transform file"}),
  #"Expanded table column" = Table.ExpandTableColumn(#"Removed other columns", "Transform file", Table.ColumnNames(#"Transform file"(#"Sample file"))),
  #"Changed column type" = Table.TransformColumnTypes(#"Expanded table column", {{"Task_ID", type text}, {"Snapshot_Date", type date}, {"Task_Status", type text}, {"Progress_Pct", Int64.Type}, {"Actual_Completion_Date", type date}, {"Delay_Reason_ID", type text}, {"Actual_Effort_Hours_To_Date", type number}}),
  #"Divided column" = Table.TransformColumns(#"Changed column type", {{"Progress_Pct", each _ / 100, type number}}),
  #"Changed column type 1" = Table.TransformColumnTypes(#"Divided column", {{"Progress_Pct", Percentage.Type}}),
  #"Merged queries" = Table.NestedJoin(#"Changed column type 1", {"Task_ID"}, Dim_Task, {"Task_ID"}, "Dim_Task", JoinKind.LeftOuter),
  #"Expanded Dim_Task" = Table.ExpandTableColumn(#"Merged queries", "Dim_Task", {"Project_ID", "Priority", "Planned_Start_Date", "Planned_End_Date", "Estimated_Effort_Hours"}, {"Project_ID", "Priority", "Planned_Start_Date", "Planned_End_Date", "Estimated_Effort_Hours"}),
  #"Added custom 1" = Table.AddColumn(#"Expanded Dim_Task", "Is_Overdue", each if [Planned_End_Date] < [Snapshot_Date]
and [Task_Status] <> "Completed"
then 1 else 0),
  #"Added custom 2" = Table.AddColumn(#"Added custom 1", "Day_Overdue", each if [Is_Overdue] = 1
then Duration.Days ([Snapshot_Date] - [Planned_End_Date])
else 0),
  #"Added custom 3" = Table.AddColumn(#"Added custom 2", "Completion_Delays_Date", each if[Task_Status] = "Completed" and
[Actual_Completion_Date] <> null and
[Actual_Completion_Date] > [Planned_End_Date] then
Duration.Days([Actual_Completion_Date] - [Planned_End_Date]) else 0),
  #"Added custom 4" = Table.AddColumn(#"Added custom 3", "Effort_Variance_Hours", each [Actual_Effort_Hours_To_Date] - [Estimated_Effort_Hours]),
  #"Changed column type 2" = Table.TransformColumnTypes(#"Added custom 4", {{"Is_Overdue", Int64.Type}, {"Day_Overdue", Int64.Type}, {"Completion_Delays_Date", Int64.Type}, {"Effort_Variance_Hours", type number}}),
  #"Merged queries 1" = Table.NestedJoin(#"Changed column type 2", {"Task_ID", "Snapshot_Date"}, Previous_Month_Effort_Hours, {"Task_ID", "Next_Snapshot_Date"}, "Previous_Month_Effort_Hours", JoinKind.LeftOuter),
  #"Expanded Previous_Month_Effort_Hours" = Table.ExpandTableColumn(#"Merged queries 1", "Previous_Month_Effort_Hours", {"Previous_Effort_Hours"}, {"Previous_Effort_Hours"}),
  #"Added custom 5" = Table.AddColumn(#"Expanded Previous_Month_Effort_Hours", "Monthly_Effort_Hours", each [Actual_Effort_Hours_To_Date] -
(if [Previous_Effort_Hours] = null then
0 else [Previous_Effort_Hours])),
  #"Changed column type 3" = Table.TransformColumnTypes(#"Added custom 5", {{"Monthly_Effort_Hours", type number}}),
  #"Removed columns" = Table.RemoveColumns(#"Changed column type 3", {"Source.Name"})
in
  #"Removed columns"
```

## Refresh and validation

- Download the source workbooks into the Master_Data and Monthly_Task_Updates folders. Update each Power Query Source step or its data source path before refreshing.
- Check that each workbook has the expected worksheet and field names. Verify numeric, date, percentage and logical types after import.
- Confirm 30 project master rows, 1,500 task master rows, 150 milestone rows, 8 delay reasons and 10,807 fact snapshots in the supplied dataset.
- Check uniqueness of Task_ID + Snapshot_Date and match rates to the master task table. A left join retains unmatched snapshots, so missing master dates or estimate fields require review.
- Confirm overdue flags are 0/1, late-day fields are nonnegative, and only unfinished tasks past their due dates are flagged as currently overdue.
- Verify progress stays between 0 and 1 and investigate negative monthly effort increments or missing intermediate snapshots.
- The M columns are evaluated at refresh. DAX measures respond to the current report filters and reporting cutoff; do not replace date-aware DAX calculations with unrestricted sums of repeated cumulative values.

## Model-generated objects

Dim_Date, Dim_Reporting_Month and Metrics are DAX calculated tables; Dim_Task[Activity_Group] is a DAX calculated column. They are documented in the [data dictionary](Data_Dictionary.md), not as Power Query transformations.
