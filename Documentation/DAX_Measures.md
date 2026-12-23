# DAX Measures

Technical reference for the 39 measures in the Power BI Project Management Analytics Dashboard. All measures are stored in the `Metrics` table. Names and expression tokens follow the saved semantic model; whitespace is normalized.

Related documentation: [Data dictionary](Data_Dictionary.md) · [Power Query transformations](Power_Query_Transformations.md).

## Evaluation model

- **Reporting cutoff:** `Dim_Reporting_Month` is a disconnected month-end selector. Measures retrieve its selected date explicitly.
- **Snapshot KPIs:** current incomplete, overdue and blocked task counts use an exact `Fact_Task[Snapshot_Date]` filter. The active calendar relationship is cleared where it would conflict with the cutoff.
- **Period comparisons:** month-over-month measures evaluate the current count, replace the reporting-month filter with the previous month-end, and subtract. Other project or department filters remain in effect.
- **Historical charts:** `Dim_Date` supplies the chart month. Historical overdue/blocked counts replace the reporting selector for each point, while monthly effort uses the natural snapshot-date relationship.
- **Project-level classification:** unique project IDs are iterated under their own context so that a project counts once, even when it contains many qualifying tasks.

## Measure groups

- [Reporting cutoff and project priority](#reporting-cutoff-and-project-priority) (8 measures)
- [Overdue task KPIs](#overdue-task-kpis) (6 measures)
- [Blocked task KPIs and trend](#blocked-task-kpis-and-trend) (4 measures)
- [Overdue rate and project risk](#overdue-rate-and-project-risk) (6 measures)
- [Historical trend, effort and workload](#historical-trend-effort-and-workload) (10 measures)
- [Project timeline and progress](#project-timeline-and-progress) (5 measures)

## Measure definitions

## Reporting cutoff and project priority

### Selected Reporting Date

**Purpose:** Establish a single reporting cutoff for historical analysis. A PMO may review May even when December records exist; using TODAY would answer a different question.

**Dependencies:** Dim_Reporting_Month[Reporting_date] contains one month-end per reporting month. Its Year-Month slicer determines which dates remain visible. MAX supplies a default when no single date is selected.

```dax
Selected Reporting Date =
SELECTEDVALUE(Dim_Reporting_Month[Reporting_date], MAX(Dim_Reporting_Month[Reporting_date]))
```

**Calculation and interpretation:** SELECTEDVALUE returns the only visible date; otherwise MAX returns the latest visible date. If May 2025 is selected, the result is 31 May 2025. With all reporting months selected, it is 31 December 2025. If no rows are visible, both can return blank. This measure captures the date; other measures decide how to use it.

**Report usage:** All report pages; cutoff for downstream measures.

### Active Projects

**Purpose:** Determine how many projects were underway at the reporting cutoff; this measures portfolio workload and resource demand, not the number of projects that have ever existed.

**Dependencies:** Project_ID is the unique project identifier; Project_Start_Date tells us whether work has started; Actual_End_Date tells us whether the project has already finished; Selected Reporting Date provides the as-of cutoff. All three project columns come from Dim_Project.

```dax
Active Projects =
VAR Selecteddate= [Selected Reporting date]
RETURN
CALCULATE(
    DISTINCTCOUNTNOBLANK(Dim_Project[Project_ID]),
    FILTER(
        Dim_Project,
        Dim_Project[Project_Start_Date] <= [Selected Reporting date]
        &&(
            ISBLANK(Dim_Project[Actual_End_Date])
            || Dim_Project[Actual_End_Date] > [Selected Reporting date]
)))
```

**Calculation and interpretation:** FILTER checks each project. Start <= cutoff AND (actual end is blank OR later than cutoff). DISTINCTCOUNTNOBLANK counts the qualifying IDs under CALCULATE. Example: a project starting 1 February and ending 10 June is active at 31 May but not at 30 June. A project ending exactly on the cutoff is completed, not active. The declared Selecteddate variable is unused in the saved code; the measure calls the reporting-date measure again. The data has valid start dates; guard blank starts if the source changes.

**Report usage:** Project Overview — active-project KPI.

### Incompelete tasks

**Purpose:** Measure outstanding work at a chosen month end. The backlog is the base population for task-priority classification and the overdue rate; it is not limited to delayed tasks.

**Dependencies:** Fact_Task[Task_ID] uniquely identifies a task across snapshots; Snapshot_Date selects the one monthly observation; Task_Status distinguishes Completed from all other statuses. The selected reporting date sets the snapshot.

```dax
Incompelete tasks =
VAR selecteddate = [Selected Reporting date]
RETURN
CALCULATE(
    DISTINCTCOUNT(Fact_Task[Task_ID]),
    REMOVEFILTERS(Dim_Date),
    Fact_Task[Snapshot_Date] = selecteddate,
    Fact_Task[Task_Status] <> "Completed"
)
```

**Calculation and interpretation:** REMOVEFILTERS(Dim_Date) prevents the chart calendar from overriding the reporting cutoff. CALCULATE selects Fact_Task rows whose snapshot equals that cutoff and status is not Completed, then DISTINCTCOUNT counts each task once. In May there are 272 incomplete tasks across all departments. If a task is missing from that snapshot, this formula does not carry it forward. The spelling Incompelete is retained from the model.

**Report usage:** Supporting count for backlog, priority and overdue-rate measures.

### Active projects MOM Change

**Purpose:** Show whether project workload grew or shrank since the previous reporting month. A positive change is not necessarily good: new work or fewer completions can increase workload.

**Dependencies:** The selected month-end and [Active Projects] supply current date and count. EOMONTH derives the previous date. Dim_Reporting_Month is the slicer table, so its filters must be replaced when calculating the previous count.

```dax
Active projects MOM Change =
VAR Currentdate= [Selected Reporting date]
VAR Previousdate = EOMONTH(Currentdate, -1)
VAR Currentvalue = [Active Projects]
VAR Previousvalue=
CALCULATE (
    [Active Projects],
    REMOVEFILTERS(Dim_Reporting_Month),
    Dim_Reporting_Month[Reporting_date] = Previousdate
)
RETURN
IF(
    Previousdate < DATE(2025,1,1), BLANK(),
    Currentvalue - Previousvalue
)
```

**Calculation and interpretation:** Store current value first. Then CALCULATE reevaluates [Active Projects] after REMOVEFILTERS clears the reporting-month table and an equality filter applies the previous month-end. Return current minus previous; before January 2025 there is no prior observation, so return BLANK. April has 26 active projects and May has 27: +1 project. Hardcoded 2025-01-01 must be updated if the reporting range changes.

**Report usage:** Numeric input to the active-project change label.

### Active project MOM Display

**Purpose:** Make the change card immediately readable by explicitly adding a plus sign to increases; it is a display measure, not another analysis.

**Dependencies:** [Active projects MOM Change] supplies the numeric signed difference. No additional table or column is required because the business calculation is already complete.

```dax
Active project MOM Display =
VAR Change = [Active projects MOM Change]
RETURN
SWITCH(
    TRUE(),
    ISBLANK(Change), BLANK(),
    Change >0, "+" & FORMAT(Change,"0"),
    Change <0, FORMAT(Change,"0"),
    "0"
)
```

**Calculation and interpretation:** SWITCH(TRUE()) checks blank first, then positive, negative, and default zero. FORMAT(Change,"0") converts the value to text; & adds the plus symbol. Example: 1 becomes +1; -3 remains -3; blank stays blank. Use the original numeric measure for calculations and numeric formatting rules. A numeric custom format +0;-0;0 is an alternative.

**Report usage:** Project Overview — active-project KPI change label.

### Critical priority Projects

**Purpose:** Identify active projects needing the strongest operational attention because they contain one or more unfinished Critical tasks.

**Dependencies:** Dim_Project[Project_ID] defines one candidate per project; [Active Projects] filters out completed/upcoming projects; [Incompelete tasks] gives unfinished work; Dim_Task[Priority] identifies criticality. The project-to-task relationship is required to assign tasks to the right project.

```dax
Critical priority Projects =
COUNTROWS (
    FILTER(
        VALUES(Dim_Project[Project_ID]),
        CALCULATE([Active Projects]) >0
        && CALCULATE(
            [Incompelete tasks],
            Dim_task[Priority] = "Critical"
        ) >0
    )
)
```

**Calculation and interpretation:** VALUES returns visible project IDs; FILTER evaluates each candidate. CALCULATE turns the current project row into a filter and evaluates [Active Projects] > 0, then checks incomplete Critical tasks > 0. COUNTROWS counts projects, not critical task rows. If one active project has five incomplete critical tasks it still contributes only one project. May: 20.

**Report usage:** Project Overview — active-project priority breakdown.

### High priority Projects

**Purpose:** Identify the next tier of active projects needing attention, without counting Critical projects a second time.

**Dependencies:** Project_ID and [Active Projects] identify active candidates; [Incompelete tasks] and Dim_Task[Priority] allow separate counts for Critical and High tasks. Two counts are required to enforce mutual exclusion.

```dax
High priority Projects =
COUNTROWS (
    FILTER(
        VALUES(Dim_Project[Project_ID]),
        CALCULATE([Active Projects]) >0
        && CALCULATE(
            [Incompelete tasks],
            Dim_task[Priority] = "Critical"
        )= 0
        &&
        CALCULATE (
            [Incompelete tasks],
            Dim_task[Priority] = "High"
        ) >0
    )
)
```

**Calculation and interpretation:** Iterate visible project IDs; keep only active projects with zero incomplete Critical tasks AND at least one incomplete High task. A project with 2 Critical and 4 High unfinished tasks is classified Critical, not High; a project with zero Critical and 4 High is High. May: 5. In ordinary DAX equality, blank is treated as zero in the = 0 check.

**Report usage:** Project Overview — active-project priority breakdown.

### Medium/Low  Priority Projects

**Purpose:** Complete the priority breakdown so the three project categories add up to all active projects.

**Dependencies:** [Active Projects] is the total; [Critical priority Projects] and [High priority Projects] are mutually exclusive subgroups. Reusing them avoids reimplementing their logic.

```dax
Medium/Low  Priority Projects =
[Active Projects] -[Critical priority Projects] -[High priority Projects]
```

**Calculation and interpretation:** Subtract the first two categories from the total. May: 27 - 20 - 5 = 2 projects. This is a residual category, not a direct test for Medium/Low. Active projects with no incomplete tasks or no classified higher-priority tasks are included; label it accordingly if that matters.

**Report usage:** Project Overview — active-project priority breakdown.

## Overdue task KPIs

### Overdue Tasks

**Purpose:** Identify unfinished tasks whose deadline is already past as of the reporting month. This is a workload and schedule warning, not simply every task ever delivered late.

**Dependencies:** Fact_Task[Task_ID] identifies tasks, Snapshot_Date chooses the reporting observation, and Is_Overdue is the Power Query flag based on planned end before snapshot and non-completion. Selected Reporting Date provides the cutoff.

```dax
Overdue Tasks =
VAR Selecteddate= [Selected Reporting date]
RETURN
CALCULATE (
    DISTINCTCOUNT(Fact_Task[Task_ID]),
    REMOVEFILTERS(Dim_Date),
    Fact_Task[Snapshot_Date] = Selecteddate,
    Fact_Task[Is_Overdue] =1
)
```

**Calculation and interpretation:** Remove the calendar filter, set Snapshot_Date to the selected date, and keep Is_Overdue = 1. Count distinct Task_IDs under CALCULATE. At 31 May there are 85 overdue tasks. A task due exactly on the reporting date is not flagged yet. A task completed late is not currently overdue; its historical lateness is stored separately.

**Report usage:** Project Overview — overdue KPI and project-delay table; Delay Analysis — delay category chart.

### Overdure task MOM Change

**Purpose:** Track whether overdue work is accumulating or being resolved compared with the previous month.

**Dependencies:** [Overdue Tasks] supplies the two counts, Selected Reporting Date and EOMONTH identify the two month ends, and the reporting-month table must be re-filtered for the previous count.

```dax
Overdure task MOM Change =
VAR Currentdate= [Selected Reporting date]
VAR Previousdate = EOMONTH(Currentdate, -1)
VAR Currentvalue = [Overdue Tasks]
VAR Previousvalue=
CALCULATE(
    [Overdue Tasks],
    REMOVEFILTERS(Dim_Reporting_Month),
    Dim_Reporting_Month[Reporting_date] = Previousdate
)
RETURN
IF(
    Previousdate < DATE(2025,1,1),BLANK(),
    Currentvalue - Previousvalue
)
```

**Calculation and interpretation:** Apply the same as-of MoM pattern as active projects: capture current value, replace the selected month with the previous month for the comparison, and subtract. April 103 vs May 85 yields -18 tasks. The first month returns blank. The typo Overdure is the saved measure name.

**Report usage:** Numeric input to the overdue-task change label.

### Overdue Task MOM Display

**Purpose:** Display a readable signed overdue-task change next to the KPI card rather than performing another calculation.

**Dependencies:** [Overdure task MOM Change] is the numeric input. No source columns are needed directly.

```dax
Overdue Task MOM Display =
VAR Change = [Overdure task MOM Change]
RETURN
SWITCH(
    TRUE(),
    ISBLANK(Change), BLANK(),
    Change >0,"+"& FORMAT(Change,"0"),
    Change <0, FORMAT(Change,"0"),
    "0"
)
```

**Calculation and interpretation:** SWITCH checks blank, positive, negative and zero. FORMAT returns text; & adds + for an increase. Example: May displays -18. Keep the numeric MoM measure for rules and arithmetic.

**Report usage:** Project Overview — overdue-task KPI change label.

### Critical overdue task

**Purpose:** Isolate overdue tasks with Critical priority so managers can escalate the most urgent blockers to delivery.

**Dependencies:** [Overdue Tasks] already counts overdue IDs at the selected snapshot; Dim_Task[Priority] identifies the critical subset. Its relationship to Fact_Task propagates the priority filter.

```dax
Critical overdue task =
CALCULATE(
    [Overdue Tasks],
    KEEPFILTERS(Dim_task[Priority] = "Critical"
    )
)
```

**Calculation and interpretation:** CALCULATE applies KEEPFILTERS(Priority = Critical), intersecting rather than replacing existing priority selections. May: 16 critical overdue tasks. This counts tasks, not projects; one project can have several.

**Report usage:** Project Overview — overdue-task priority breakdown.

### High overdue task

**Purpose:** Count overdue tasks with High priority, separately from Critical tasks so responsibility and escalation can be prioritized.

**Dependencies:** [Overdue Tasks] supplies date-aware overdue task count; Dim_Task[Priority] supplies the High filter. KEEPFILTERS preserves any existing priority context.

```dax
High overdue task =
CALCULATE(
    [Overdue Tasks],
    KEEPFILTERS(Dim_task[Priority] = "High"
    )
)
```

**Calculation and interpretation:** CALCULATE evaluates the overdue measure only for High. May: 17. Unlike the project classification, the measure does not exclude tasks merely because their project also has a Critical task: each task has its own priority.

**Report usage:** Project Overview — overdue-task priority breakdown.

### Medium Low Overdue Task

**Purpose:** Report the remaining overdue task population after critical and high tasks are separated.

**Dependencies:** [Overdue Tasks], [Critical overdue task], and [High overdue task] must use the same reporting-date and project context; the subgroups should not overlap.

```dax
Medium Low Overdue Task =
[Overdue Tasks] - [Critical overdue task] - [High overdue task]
```

**Calculation and interpretation:** Subtract the two high-priority groups from all overdue tasks. May: 85 - 16 - 17 = 52. This equals Medium 37 plus Low 15 in May. If new or unclassified priorities appear, the residual includes them too.

**Report usage:** Project Overview — overdue-task priority breakdown.

## Blocked task KPIs and trend

### Blocked task

**Purpose:** Measure work that cannot proceed because it is blocked; this signals dependencies or obstacles that need action. A blocked task may or may not be overdue.

**Dependencies:** Fact_Task[Task_ID], Snapshot_Date and Task_Status are necessary to count unique tasks whose status at the chosen month-end is Blocked. The reporting date fixes the snapshot.

```dax
Blocked task =
VAR selecteddate= [Selected Reporting date]
RETURN
CALCULATE (
    DISTINCTCOUNT(Fact_Task[Task_ID]),
    REMOVEFILTERS( Dim_Date),
    Fact_Task[Snapshot_Date]= selecteddate,
    Fact_Task[Task_Status] = "Blocked"
)
```

**Calculation and interpretation:** CALCULATE removes the separate Dim_Date filter, sets the exact snapshot, and filters Task_Status = Blocked. May: 37 blocked tasks. Do not substitute overdue tasks; they answer different questions, and the populations can overlap.

**Report usage:** Project Overview — blocked-task KPI.

### Blocked task MOM Change

**Purpose:** Show whether the number of blocked tasks is increasing or decreasing compared with last month, to monitor bottleneck trends.

**Dependencies:** Selected Reporting Date, [Blocked task], the reporting-month table and previous month-end are required for a like-for-like historical comparison.

```dax
Blocked task MOM Change =
VAR Currentdate= [Selected Reporting date]
VAR Previousdate = EOMONTH(Currentdate, -1)
VAR Currentvalue = [Blocked task]
VAR Previousvalue=
CALCULATE(
    [Blocked task],
    REMOVEFILTERS(Dim_Reporting_Month),
    Dim_Reporting_Month[Reporting_date] = Previousdate
)
RETURN
IF(
    Previousdate < DATE(2025,1,1), BLANK(),
    Currentvalue - Previousvalue
)
```

**Calculation and interpretation:** Use EOMONTH with -1; keep current count in a variable, replace the reporting filter with the previous date and reevaluate the blocked measure. April 24 to May 37 gives +13. The January comparison is blank because December 2024 is outside the dataset.

**Report usage:** Numeric input to the blocked-task change label.

### Blocked task MOM Display

**Purpose:** Format the blocked-task difference as a signed text label suitable for the KPI card.

**Dependencies:** [Blocked task MOM Change] already contains the numeric result; no independent date or task calculation is needed.

```dax
Blocked task MOM Display =
VAR Change = [Blocked task MOM Change]
RETURN
SWITCH(
    TRUE(),
    ISBLANK(Change), BLANK(),
    Change >0 , "+" & FORMAT(Change,"0"),
    Change <0, FORMAT(Change,"0"),
    "0"
)
```

**Calculation and interpretation:** The blank/positive/negative/zero SWITCH pattern returns blank, +N, -N or 0. May displays +13. It is text; use the numeric change for conditional formatting rules and calculation.

**Report usage:** Project Overview — blocked-task KPI change label.

### Blocked task trend

**Purpose:** Plot monthly blocked-task counts through the chosen reporting cutoff, rather than showing only the selected month's value. A trend helps locate sustained or worsening bottlenecks.

**Dependencies:** Dim_Date[Date] supplies each chart month, while [Selected Reporting date] supplies the cutoff from the disconnected Dim_Reporting_Month slicer. [Blocked task] uses the selected date to locate the snapshot.

```dax
Blocked task trend =
VAR AxisMonthend = EOMONTH(MAX(Dim_Date[Date]),0)
VAR selecteddate= [Selected Reporting date]
RETURN
IF(
    AxisMonthend <= [Selected Reporting date],
    CALCULATE(
        [Blocked task],
        REMOVEFILTERS(Dim_Reporting_Month),
        Dim_Reporting_Month[Reporting_date] = AxisMonthend
    )
)
```

**Calculation and interpretation:** For each chart point, EOMONTH(MAX(Dim_Date[Date]),0) finds its month end. If that date is on/before the selected cutoff, remove reporting-month filters and set Reporting_date to the chart month-end; this reevaluates [Blocked task] for that month. Future points return blank. With May selected, April displays 24 and May 37; June is blank. The selecteddate variable in the saved expression is unused.

**Report usage:** Project Overview — historical task-status charts.

## Overdue rate and project risk

### Overdue Task Rate

**Purpose:** Normalize overdue work by the size of the incomplete-task backlog. Comparing 20 overdue tasks in a project with 25 incomplete tasks is very different from 20 out of 100.

**Dependencies:** [Overdue Tasks] is the numerator; [Incompelete tasks] is the appropriate denominator because completed work cannot currently be overdue under the flag logic. Both use the same snapshot date.

```dax
Overdue Task Rate =
DIVIDE([Overdue Tasks], [Incompelete tasks],0)
```

**Calculation and interpretation:** DIVIDE performs safe division and returns 0 if the denominator is zero or blank. May: 85 / 272 = 31.25% (display as percentage, not multiplied by 100). A zero due to missing data or no incomplete tasks is not evidence of a healthy backlog; consider BLANK when no comparison is meaningful.

**Report usage:** Project Overview — overdue rate and risk classification.

### Overdue rate Subtitle

**Purpose:** Give the reader the underlying counts behind the rate; a percentage alone can hide the denominator and scale.

**Dependencies:** [Overdue Tasks] and [Incompelete tasks] supply the numerator and denominator. FORMAT adds thousands separators/whole-number display.

```dax
Overdue rate Subtitle =
FORMAT(
    [Overdue Tasks],"#,0") & " of "
& FORMAT([Incompelete tasks],"#,0")
& " incomplete tasks are overdue"
```

**Calculation and interpretation:** Join formatted counts with literal text using &. For May, the result is '85 of 272 incomplete tasks are overdue'. This is dynamic text and should not be used as a number.

**Report usage:** Project Overview — explanatory KPI subtitle.

### High Risk projects

**Purpose:** Classify active projects with a serious schedule risk: more than 25% of incomplete tasks overdue, OR the project's planned deadline already missed.

**Dependencies:** Project_ID defines candidates; [Active Projects] ensures only ongoing projects count; [Overdue Task Rate] measures overdue severity; Dim_Project[Planned_End_Date] plus selected cutoff identifies missed deadlines.

```dax
High Risk projects =
VAR Reportingdate = [Selected Reporting date]
RETURN
COUNTROWS (
    FILTER(
        VALUES(Dim_Project[Project_ID]),
        VAR IsActive =
        CALCULATE([Active Projects]) >0
        VAR Overduerate =
        CALCULATE([Overdue Task rate])
        VAR deadlinemissed=
        CALCULATE (
            MAX(Dim_Project[Planned_End_Date]))
        <Reportingdate
        RETURN
        IsActive && (Overduerate >0.25 || deadlinemissed)
))
```

**Calculation and interpretation:** Iterate visible projects. Within each, calculate activity, overdue rate, and deadline missed; count when active AND either risk test holds. The comparison is strictly >25%, not >=25%. Example: 30% overdue is high risk even if the end date is future; 5% overdue is high risk if its planned end is past. May: 14 projects. Guard blank deadlines if source data may be incomplete.

**Report usage:** Project Overview — active-project risk donut.

### Overdue Critical Milestone

**Purpose:** Flag important delivery promises whose planned date passed without completion as of the report cutoff. A milestone is a key event, not a task snapshot.

**Dependencies:** Fact_Milestone rows provide Is_Critical, Planned_Date and Actual_Completion_Date. The selected reporting date allows historic assessment. Project_ID relationship allows a project/department filter.

```dax
Overdue Critical Milestone =
VAR reportingdate = [Selected Reporting date]
RETURN
CALCULATE (
    COUNTROWS(Fact_Milestone),
    FILTER(
        Fact_Milestone,
        Fact_Milestone[Is_Critical] = TRUE()
        && Fact_Milestone[Planned_Date] < reportingdate
        && (
            ISBLANK(Fact_Milestone[Actual_Completion_Date])
            || Fact_Milestone [Actual_Completion_Date] > reportingdate
        )
))
```

**Calculation and interpretation:** FILTER keeps rows where Is_Critical is TRUE, Planned_Date is strictly earlier than reporting date, and actual completion is blank or after the cutoff. COUNTROWS counts qualifying milestones. Example: planned 15 April, completed 3 June, is overdue on 31 May but not at 30 June. December: 7 critical overdue milestones across projects.

**Report usage:** Delay Analysis — critical overdue milestone KPI; supports risk classification.

### Medium Risk projects

**Purpose:** Identify active projects that need monitoring but do not already meet the High Risk rule; this makes risk categories mutually exclusive.

**Dependencies:** [Active Projects], [Overdue Task Rate], Dim_Project[Planned_End_Date], [Selected Reporting date] and [Overdue Critical Milestone] give the activity, severity, deadline and critical milestone tests per project.

```dax
Medium Risk projects =
COUNTROWS (
    FILTER(
        VALUES(Dim_Project[Project_ID]),
        VAR IsActive =
        CALCULATE([Active Projects]) >0
        VAR IsHighRisk =
        CALCULATE([Overdue Task rate]) >0.25
        || CALCULATE( MAX(Dim_Project[Planned_End_Date]))
        < [Selected Reporting date]
        VAR IsMediumRisk =
        CALCULATE([Overdue Task rate]) > 0.10
        || CALCULATE([Overdue Critical Milestone]) >0
        RETURN
        IsActive && NOT(IsHighRisk) && IsMediumRisk
    )
)
```

**Calculation and interpretation:** VALUES + FILTER evaluate each project. IsHighRisk repeats the high-risk tests (>25% or deadline missed); IsMediumRisk is >10% overdue OR at least one overdue critical milestone. Return active AND NOT(high risk) AND medium criterion. Example: 20% overdue, no missed planned end, qualifies as medium. Exactly 10% is not enough absent a milestone. May: 7 projects. This repeats logic rather than referencing [High Risk projects]; keep thresholds synchronized if modified.

**Report usage:** Project Overview — active-project risk donut.

### Low Risk Projects

**Purpose:** Complete the risk mix by reporting the remaining active projects after high and medium risks are separated.

**Dependencies:** [Active Projects], [High Risk projects] and [Medium Risk projects] are aligned to the same active project set and reporting date.

```dax
Low Risk Projects =
[Active Projects] - [High Risk projects] - [Medium Risk projects]
```

**Calculation and interpretation:** Subtract high and medium counts from active total. May: 27 - 14 - 7 = 6. Low risk here means not flagged by the defined tests; it does not guarantee the project is safe. Missing information may affect classification.

**Report usage:** Project Overview — active-project risk donut.

## Historical trend, effort and workload

### Overdue task trend

**Purpose:** Show past overdue-task counts through the selected report cutoff, to reveal changes month by month.

**Dependencies:** Chart month from Dim_Date, the reporting date from Dim_Reporting_Month, and [Overdue Tasks] provide three pieces: point date, cutoff, and historical measurement.

```dax
Overdue task trend =
VAR AxisMonthend = EOMONTH(MAX(Dim_Date[Date]),0)
VAR selecteddate= [Selected Reporting date]
RETURN
IF(
    AxisMonthend <= [Selected Reporting date],
    CALCULATE(
        [Overdue Tasks],
        REMOVEFILTERS(Dim_Reporting_Month),
        Dim_Reporting_Month[Reporting_date] = AxisMonthend
    )
)
```

**Calculation and interpretation:** Compute chart month-end; IF it is <= selected reporting date, clear reporting-month filters and set reporting date to the chart point. [Overdue Tasks] then removes Dim_Date filters and reads the matching snapshot. Example: with May selected, April 103, May 85, June blank. The declared selecteddate variable is unused in saved code. Use year-month instead of month alone if extending multiple years.

**Report usage:** Project Overview — historical overdue/blocked task trend.

### Avg Delay days

**Purpose:** Quantify how severe existing overdue tasks are, not just how many there are. This helps prioritize projects with long-running delays.

**Dependencies:** Fact_Task[Day_Overdue] gives days late for a snapshot; Is_Overdue = 1 ensures only current overdue tasks are averaged; Snapshot_Date matches the reporting cutoff.

```dax
Avg Delay days =
VAR selecteddate = [Selected Reporting date]
RETURN
CALCULATE(
    AVERAGE(Fact_Task[Day_Overdue]),
    REMOVEFILTERS(Dim_Date),
    Fact_Task[Snapshot_Date] = selecteddate,
    Fact_Task[Is_Overdue] = 1
)
```

**Calculation and interpretation:** CALCULATE clears Dim_Date, filters to the selected snapshot and overdue rows, and computes AVERAGE of days overdue. May: about 25.85 days. Example: two overdue tasks 5 and 15 days late average 10; an on-time task should not dilute that average. This is row-weighted; the saved data has one row per task per snapshot.

**Report usage:** Project Overview — delay KPI and project-delay table.

### Actual Effort hours

**Purpose:** Measure cumulative hours invested as of the selected reporting month, to understand resource consumption and compare with the original estimate.

**Dependencies:** Fact_Task[Actual_Effort_Hours_To_Date] is cumulative actual work per task at each monthly snapshot. Snapshot_Date and selected reporting date are needed to avoid summing repeated cumulative amounts over multiple months.

```dax
Actual Effort hours =
VAR reportingdate= [Selected Reporting date]
RETURN
CALCULATE (
    SUM(Fact_Task[Actual_Effort_Hours_To_Date]),
    REMOVEFILTERS(Dim_Date),
    Fact_Task[Snapshot_Date] = reportingdate
)
```

**Calculation and interpretation:** SUM only the target snapshot rows under CALCULATE, after REMOVEFILTERS(Dim_Date). May: 33,014.4 hours; December: 80,388.8 hours. If Jan has 20 cumulative hours and Feb 35, February's cumulative actual is 35, not 55. Missing snapshots could omit tasks from the total.

**Report usage:** Project Overview — effort KPI; Delay Analysis — effort table.

### Monthly effort Hours

**Purpose:** Measure work done during a month (incremental actual hours), a different question from total effort to date.

**Dependencies:** Fact_Task[Monthly_Effort_Hours] was prepared in Power Query by subtracting the previous snapshot's cumulative effort from the current total. The filter context supplies which months, projects or departments to sum.

```dax
Monthly effort Hours =
SUM(Fact_Task[Monthly_Effort_Hours])
```

**Calculation and interpretation:** SUM adds incremental effort. Example: January 20 cumulative, February 35 cumulative gives February 15 hours. Without a date filter this measure sums increments across all visible months; it does not automatically use the report cutoff. Measures that need one snapshot add an explicit filter.

**Report usage:** Supporting measure for workload and monthly effort trend.

### Department Workload Hours

**Purpose:** Show which departments and activity groups consumed the most work in the selected reporting month, supporting resource distribution discussions.

**Dependencies:** [Monthly effort Hours] measures incremental hours, Fact_Task[Snapshot_Date] selects one monthly record, and Dim_Project[Department] and Dim_Task[Activity_Group] filter tasks via the model relationships.

```dax
Department Workload Hours =
VAR reportingdate= [Selected Reporting date]
RETURN
CALCULATE(
    [Monthly effort Hours],
    REMOVEFILTERS(Dim_Date),
    Fact_Task [Snapshot_Date] = reportingdate
)
```

**Calculation and interpretation:** CALCULATE removes Dim_Date filters, sets the snapshot to the chosen reporting date, and sums monthly effort using the reusable measure. May total across departments: 7,263.9 hours. The stacked department chart divides that total among work categories.

**Report usage:** Project Overview — workload by department and activity group.

### Estimated Effort Hours

**Purpose:** Compare actual cumulative work with estimates for exactly the tasks present in the selected snapshot. Including tasks not yet represented would make the comparison unfair.

**Dependencies:** Fact_Task[Task_ID] and Snapshot_Date identify observed tasks; Dim_Task[Task_ID] matches the master list; Dim_Task[Estimated_Effort_Hours] stores one estimate per task. The normal relationship filters from dimension to fact, not back from fact to dimension, so the selected task IDs must be transferred.

```dax
Estimated Effort Hours =
VAR reportingdate = [Selected Reporting date]
VAR Snapshottask =
CALCULATETABLE(
    VALUES(Fact_Task[Task_ID]),
    REMOVEFILTERS(Dim_Date),
    Fact_Task [Snapshot_Date] = reportingdate
)
RETURN
CALCULATE (
    SUM(Dim_task[Estimated_Effort_Hours]),
    KEEPFILTERS(
        TREATAS(Snapshottask, Dim_task[Task_ID])
))
```

**Calculation and interpretation:** CALCULATETABLE creates a distinct task-ID list at the selected snapshot (removing Dim_Date). TREATAS applies that list as a filter to Dim_Task[Task_ID]; KEEPFILTERS intersects it with existing filters. SUM estimates from the master only for those tasks. May: 35,432 hours. Example: master contains A=40h, B=60h, C=30h; if snapshot contains A and B only, estimate=100h, not 130h.

**Report usage:** Delay Analysis — project effort table.

### Effort Variance Hours

**Purpose:** Measure whether hours invested exceed or remain below the planned estimate. Positive variance signals additional effort consumption, not necessarily a financial cost overrun.

**Dependencies:** [Actual Effort hours] and [Estimated Effort Hours] must refer to the same snapshot task population; both are in hours, making subtraction meaningful.

```dax
Effort Variance Hours =
[Actual Effort hours] -[Estimated Effort Hours]
```

**Calculation and interpretation:** Actual minus estimated. May: 33,014.4 - 35,432 = -2,417.6 hours. December: 80,388.8 - 70,456 = +9,932.8 hours. A negative value on unfinished work can mean hours are still to be spent, not guaranteed savings.

**Report usage:** Delay Analysis — effort table and projects-above-estimate calculation.

### Active Departments

**Purpose:** Count how many departments have at least one active project at the reporting date, a simple measure of portfolio coverage.

**Dependencies:** Dim_Project[Department] gives the group; Project_Start_Date and Actual_End_Date determine project activity; [Selected Reporting date] defines as-of date.

```dax
Active Departments =
VAR Reportingdate= [Selected Reporting date]
RETURN
CALCULATE(
    DISTINCTCOUNT(Dim_Project[Department]),
    FILTER(
        'Dim_Project',
        Dim_Project[Project_Start_Date] <= Reportingdate
        && (
            ISBLANK(Dim_Project[Actual_End_Date])
            || Dim_Project[Actual_End_Date] > [Selected Reporting date]
        )
))
```

**Calculation and interpretation:** Apply the active-project filter, then DISTINCTCOUNT departments. Example: three active projects in Cloud Engineering and two in Digital Solutions count as two departments. May: 5. DISTINCTCOUNT includes blank as a value, so invalid department values should be cleaned.

**Report usage:** Project Overview — active department KPI.

### Projects Above Estimate

**Purpose:** Count projects whose cumulative hours already exceed the estimated hours, enabling management to focus on high-effort projects and possible planning problems.

**Dependencies:** Dim_Project[Project_ID] gives the candidate projects, and [Effort Variance Hours] compares actual with estimate for each selected snapshot. Requires project-to-task propagation.

```dax
Projects Above Estimate =
COALESCE(
    COUNTROWS (
        FILTER(
            VALUES(Dim_Project[Project_ID]),
            CALCULATE([Effort Variance Hours]) >0
        )
    ),0
)
```

**Calculation and interpretation:** FILTER(VALUES(Project_ID)) checks each project's CALCULATE variance > 0. COUNTROWS counts qualifying projects; COALESCE returns zero instead of blank when none qualify. May: 8 projects. The measure does not explicitly require projects to be active; completed projects can be included.

**Report usage:** Delay Analysis — projects above estimate KPI.

### Monthly Effort trend

**Purpose:** Plot the work performed each month through the reporting cutoff, showing workload peaks and changes over time.

**Dependencies:** Dim_Date[Date] controls each chart point, Selected Reporting Date is the last month to show, and [Monthly effort Hours] sums the increment. The active Dim_Date -> Fact_Task Snapshot_Date relationship supplies the month filtering.

```dax
Monthly Effort trend =
VAR AxisMonth = EOMONTH(MAX(Dim_Date[Date]),0)
VAR Reportingdate = [Selected Reporting date]
RETURN
IF(
    AxisMonth <= Reportingdate,
    [Monthly effort Hours]
)
```

**Calculation and interpretation:** Compute chart month-end; if it is <= cutoff, return [Monthly effort Hours] within the current chart month. Otherwise return blank. Unlike the blocked/overdue trend, no reporting filter replacement is necessary because the monthly effort base measure uses the natural calendar relationship rather than the reporting-date measure. April 7,754.6h and May 7,263.9h. June hidden when May selected.

**Report usage:** Delay Analysis — monthly effort chart.

## Project timeline and progress

### Project Status

**Purpose:** Label individual projects for the timeline as Unknown, Upcoming, Completed or Active at the chosen date. The same project can have different historical statuses.

**Dependencies:** Dim_Project[Project_ID] determines whether a single project is being displayed; Project_Start_Date and Actual_End_Date identify before-start and after-completion boundaries; reporting cutoff defines evaluation time.

```dax
Project Status =
VAR ReportingDate = [Selected Reporting date]
VAR StartDate =
SELECTEDVALUE(Dim_Project[Project_Start_Date])
VAR CompletionDate=
SELECTEDVALUE(Dim_Project[Actual_End_Date])
RETURN
IF(
    HASONEVALUE(
        Dim_Project[Project_ID]),
    SWITCH(
        TRUE(),
        ISBLANK(StartDate), "Unknown",
        StartDate > ReportingDate , "Upcoming",
        NOT ISBLANK(CompletionDate)
        && CompletionDate <= ReportingDate, "Completed",
        "Active"
))
```

**Calculation and interpretation:** Use HASONEVALUE to avoid ambiguous labels for a group. SELECTEDVALUE retrieves dates. SWITCH(TRUE()) checks missing start, start after reporting, actual completion on/before reporting, then defaults to Active. Example: start 1 March, finish 10 June; upcoming in February, active in May, completed in June. At a department aggregate with multiple projects the result is blank.

**Report usage:** Project Timeline — Gantt detail column.

### Project Status Colour

**Purpose:** Use status as the basis for visual colors so a manager can recognize project status directly on the timeline.

**Dependencies:** [Project Status] is the single semantic input. The fixed hexadecimal color strings are presentation choices, not additional business calculations.

```dax
Project Status Colour =
SWITCH(
    [Project Status],
    "Completed", "#253858",
    "Active", "#F28C83",
    "Upcoming","#F8C8A5",
    "#9CA3AF"
)
```

**Calculation and interpretation:** SWITCH matches Completed to navy (#253858), Active to coral (#F28C83), Upcoming to peach (#F8C8A5), and anything else to gray (#9CA3AF). Use Format visual > Rows > Colors with Field value referencing this measure; the visual's bars/progress can inherit it. This is a text measure. Ensure status labels also remain visible so color is not the only cue.

**Report usage:** Project Timeline — conditional row coloring.

### Actual Completion date

**Purpose:** Display only completion dates that were already known as of the selected report cutoff, to avoid showing a future completion as if it had occurred.

**Dependencies:** Dim_Project[Project_ID] checks single-project context, Actual_End_Date provides recorded end, and Selected Reporting Date defines which dates are eligible.

```dax
Actual Completion date =
VAR Reportingdate = [Selected Reporting date]
VAR ActualEnd =
SELECTEDVALUE(Dim_Project[Actual_End_Date])
RETURN
IF(
    HASONEVALUE(Dim_Project[Project_ID])
    && NOT ISBLANK(ActualEnd)
    && ActualEnd <= Reportingdate,
    ActualEnd,
    BLANK()
)
```

**Calculation and interpretation:** Return actual end only when one project is selected, actual end is nonblank, and it is on/before cutoff. Otherwise blank. Example: end 10 June is hidden in May, displayed in June. This measure is intended as a detail column of the Gantt, not as a sum or count.

**Report usage:** Project Timeline — actual completion detail.

### Project Schedule Variance

**Purpose:** Show how many calendar days a project is ahead of or behind its planned completion date. Active projects past due accumulate days until reporting cutoff.

**Dependencies:** Project_ID ensures a single project, Project_Start_Date detects upcoming projects, Planned_End_Date is the baseline, Actual_End_Date gives final delivery, and selected reporting date provides the as-of reference for ongoing work.

```dax
Project Schedule Variance =
VAR Reportingdate= [Selected Reporting date]
VAR Startdate=
SELECTEDVALUE(Dim_Project[Project_Start_Date])
VAR Plannedend=
SELECTEDVALUE(Dim_Project[Planned_End_Date])
VAR Actualend =
SELECTEDVALUE(Dim_Project[Actual_End_Date])
RETURN
IF(
    NOT
    HASONEVALUE(Dim_Project[Project_ID])
    || ISBLANK(Startdate)
    || ISBLANK(Plannedend),
    BLANK(),
    SWITCH(
        TRUE(),
        Startdate > Reportingdate , BLANK(),
        NOT ISBLANK(Actualend)
        && Actualend <= Reportingdate,
        DATEDIFF(Plannedend, Actualend,DAY),
        Plannedend<Reportingdate,
        DATEDIFF( Plannedend, Reportingdate, DAY),
        0
    )
)
```

**Calculation and interpretation:** Return blank for group rows or missing start/planned dates; upcoming projects are blank. If already completed, DATEDIFF(planned, actual, DAY) gives signed schedule variance. If outstanding and past planned end, compare planned with reporting date. Otherwise 0. Example plan 10 June, completed 15 June = +5 days; finished 6 June = -4; still active at 30 June = +20. Zero for an active project means deadline not yet missed, not necessarily on track.

**Report usage:** Project Timeline — schedule variance detail.

### Project Progress%

**Purpose:** Estimate project completion using effort-weighted task progress: a large task should influence overall progress more than a small task. This drives the filled portion of the Gantt bar.

**Dependencies:** Dim_Task[Task_ID] defines unique tasks, Estimated_Effort_Hours supplies weights and denominator, Fact_Task[Snapshot_Date] identifies the latest available snapshot at/before the reporting date, Fact_Task[Progress_Pct] contains the 0–1 completion fraction, and the selected date limits historical information.

```dax
Project Progress% =
VAR ReportingDate= [Selected Reporting date]
VAR WeightedProgress =
SUMX(
    VALUES(Dim_task[Task_ID]),
    VAR estimatedHours =
    CALCULATE (
        MAX(Dim_task[Estimated_Effort_Hours])
    )
    VAR Latestsnapshot=
    CALCULATE (
        MAX( Fact_Task[Snapshot_Date]),
        REMOVEFILTERS(Dim_Date),
        Fact_Task[Snapshot_Date] <= ReportingDate
    )
    VAR TasKprogress =
    CALCULATE(
        MAX(Fact_Task[Progress_Pct]),
        REMOVEFILTERS(Dim_Date),
        Fact_Task[Snapshot_Date] = Latestsnapshot
    )
    RETURN
    estimatedHours * COALESCE(TasKprogress,0)
)
VAR TotalEstimatedhours =
SUM(Dim_task[Estimated_Effort_Hours])
RETURN
DIVIDE(WeightedProgress, TotalEstimatedhours)
```

**Calculation and interpretation:** SUMX iterates tasks. CALCULATE retrieves each task's estimated hours, latest eligible snapshot after clearing Dim_Date filters, then the progress on that snapshot. COALESCE treats missing progress as zero; multiply effort weight by progress. Divide the sum of weighted progress by total estimated hours. Example A 20h at 100%, B 80h at 50%: (20×1 + 80×0.5)/100 = 60%, whereas simple average 75% would overstate completion. All visible master tasks are in the denominator, even without snapshots. If all weights total zero, DIVIDE returns blank. Validate progress is formatted as a percentage and no future snapshot is used.

**Report usage:** Project Timeline — effort-weighted Gantt progress fill.

## Validation reference

Independently calculated spot-check values from the imported dataset, with all departments and projects selected. These are data-level checks, not a live Power BI engine execution.

| Metric | April 2025 | May 2025 | December 2025 |
| --- | --- | --- | --- |
| Active projects | 26 | 27 | 15 |
| Incomplete tasks | 276 | 272 | 93 |
| Overdue tasks | 103 | 85 | 44 |
| Blocked tasks | 24 | 37 | 25 |
| Overdue rate | 37.32% | 31.25% | 47.31% |
| High / medium / low risk projects | 16 / 6 / 4 | 14 / 7 / 6 | 12 / 2 / 1 |
| Actual effort to date (h) | 25,750.5 | 33,014.4 | 80,388.8 |
| Estimated effort (h) | 28,968 | 35,432 | 70,456 |
| Monthly effort (h) | 7,754.6 | 7,263.9 | 3,547.2 |

In May the month-over-month changes are +1 active project, −18 overdue tasks and +13 blocked tasks. These are absolute count changes, not percentage changes. In December, 16 of the overdue tasks were also blocked; the groups overlap.

## Maintenance checks

- The current calendar and month-over-month lower boundary are fixed to 2025. Extend both when adding new reporting periods.
- Preserve measure names when copying formulas; dependencies refer to the saved names, including their original spelling.
- Residual priority and risk groups are calculated as the total less the explicitly classified groups. Treat missing or newly introduced categories carefully.
- Signed display labels and status colors return text; use the underlying numeric measures for arithmetic.
- Test the report with single-month, department and project selections; verify January has no preceding reporting month.
