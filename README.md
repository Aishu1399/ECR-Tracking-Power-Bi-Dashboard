# Engineering Change Request (ECR) Tracking & Release Readiness Dashboard

An interactive Power BI dashboard that helps engineering management track Engineering Change Requests (ECRs) in an automotive program, spot delays, and prioritize which ECRs need attention.

> **Disclaimer:** This is a personal portfolio project built on a **fictional, synthetic dataset**. It does not use confidential data from any company or customer, and it does not represent a real company implementation.

## 1. Business problem

In automotive product development, every design change goes through an ECR workflow (design review, technical review, approval, validation, manufacturing review, release). When ECRs stall, releases slip and programs are put at risk. Management typically asks:

- How many ECRs are open, and how many are overdue?
- Where in the workflow are ECRs waiting the longest?
- What are the main reasons for delay?
- Which programs, subsystems, and ECRs need management attention?
- What is the annualized cost impact of the changes?

This dashboard answers those questions in three pages.

## 2. Objectives

- Track total, open, overdue, and high-risk ECRs.
- Measure ECR aging and average days open against a 30-day target.
- Show how ECRs are distributed across workflow stages and validation status.
- Identify the biggest contributors to delay using a Pareto analysis.
- Provide a drill-through register so any chart can be traced to individual ECRs.

## 3. Dashboard pages

<img width="1423" height="805" alt="01_overview" src="https://github.com/user-attachments/assets/686d73bd-e2e0-48d7-a9d7-b3a130ee9465" />

| Page | Purpose |
|---|---|
| **Overview** | Headline KPIs, ECRs by workflow stage, delay reasons, average days open by program (with 30-day target), annualized cost impact by subsystem. Slicers: Program, Subsystem, Risk Level, Status. |
| **Workflow & Delay** | Open / Overdue / High Risk KPIs, ECR aging distribution, average days open by stage, delay reason Pareto, validation status by risk level. Slicers are synced with the Overview page. |
| **ECR Register** | One row per ECR (10 columns) with conditional formatting for Overdue status and High Risk. Reached by drill-through from any chart or by navigation button. |

A hidden tooltip page shows Total, Overdue, High Risk ECRs, and Average Days Open when hovering over chart elements.

## 4. Dataset

- **Source:** Fictional sample data created for this project (Excel workbook).
- **Size:** 50 ECRs, one row per ECR (`ECR_ID` is unique).
- **Programs:** C123-1, C123-2, L123-2, L123-3
- **Subsystems:** Liftgate, Door Closure, Exterior Door Trim, Interior Door Trim, Hood System
- **Key fields:** ECR_ID, Open_Date, Target_Date, Program, Subsystem, Part_Number, Owner, Current_Stage, Status (Open / Overdue / Released / Closed), Days_Open, Risk_Level, Delay_Reason, Validation_Status, Manufacturing_Status, Estimated_Cost_Impact_Per_Vehicle, Annual_Volume.
- **Cost impact:** `Estimated_Cost_Impact_Per_Vehicle × Annual_Volume`, shown in millions of Indian currency. Some values are negative and represent cost savings.

## 5. Data preparation (Power Query)

> Replace this section with the steps you actually applied in Power Query (for example: promoted headers, set data types, checked for duplicates and blanks, handled "None" in Delay_Reason). Only list what you did.

Notes on the data:
- `Delay_Reason` contains the text value **"None"** for ECRs without a delay. It is a text value, not a blank, so measures exclude it explicitly.
- Some rows have a `Current_Stage` that does not match `Status` (for example, a stage of Released with Status Open). This is a limitation of the synthetic data. Each visual uses one of the two fields consistently.

## 6. Data model

<img width="1350" height="777" alt="04_data_model" src="https://github.com/user-attachments/assets/0122c172-3edb-4037-8c4f-6e56930016d7" />

A star schema with `ECR_Data` as the fact table and single-direction relationships from the dimension tables.

| Dimension | Key | Relationship to ECR_Data |
|---|---|---|
| Dim_Date | Date → Open_Date | One to many |
| Dim_Owner | Owner | One to many |
| Dim_Part | Part_Number | One to many |
| Dim_Stage | Current_Stage | One to many (sorts workflow order) |
| Dim_Validation | Validation_Status | One to many (sorts validation order) |
| Dim_Aging | Aging Bucket | One to many (sorts aging buckets) |
| Dim_Risk | Risk_Level | One to many (sorts High, Medium, Low) |
| Readiness | ECR_ID | One to one |

Design decisions:
- **Separate sort tables** (Dim_Stage, Dim_Validation, Dim_Aging, Dim_Risk) so categories follow business order instead of alphabetical order. Adding a sort column in the fact table earlier caused a circular dependency, so I used dimension tables instead.
- **Single-direction filters** everywhere except the 1:1 Readiness relationship, to avoid ambiguity.
- **Duplicate columns** (for example Risk_Level in Readiness, Subsystem in Dim_Part) are hidden, and all visuals use the ECR_Data versions.
- Helper columns are hidden from the report view.

## 7. Key DAX measures

``` DAX
Total ECRs = DISTINCTCOUNT(ECR_Data[ECR_ID])

Open ECRs =
COALESCE(
    CALCULATE([Total ECRs], KEEPFILTERS(ECR_Data[Status] = "Open")),
    0
)

Overdue ECRs =
COALESCE(
    CALCULATE([Total ECRs], KEEPFILTERS(ECR_Data[Status] = "Overdue")),
    0
)

High Risk ECRs =
COALESCE(
    CALCULATE([Total ECRs], KEEPFILTERS(ECR_Data[Risk_Level] = "High")),
    0
)

Average Days Open = AVERAGE(ECR_Data[Days_Open])

On Time ECRs = CALCULATE([Total ECRs], ECR_Data[Days_Open] <= 30)

On-Time Rate = DIVIDE([On Time ECRs], [Total ECRs], 0)
```

**Pareto analysis of delay reasons** (excludes "None", and handles ties alphabetically so the cumulative line is correct):

``` DAX
Delay Reason ECRs =
CALCULATE(
    DISTINCTCOUNT(ECR_Data[ECR_ID]),
    KEEPFILTERS(ECR_Data[Delay_Reason] <> "None")
)

Cumulative Delay ECRs =
VAR CurrentReason = SELECTEDVALUE(ECR_Data[Delay_Reason])
VAR CurrentCount  = [Delay Reason ECRs]
VAR AllReasons    = ALLSELECTED(ECR_Data[Delay_Reason])
RETURN
IF(
    ISBLANK(CurrentCount),
    BLANK(),
    SUMX(
        FILTER(
            AllReasons,
            VAR ReasonCount = [Delay Reason ECRs]
            VAR ReasonName  = ECR_Data[Delay_Reason]
            RETURN
                ReasonCount > CurrentCount
                || ( ReasonCount = CurrentCount && ReasonName <= CurrentReason )
        ),
        [Delay Reason ECRs]
    )
)

Cumulative Delay % =
DIVIDE(
    [Cumulative Delay ECRs],
    CALCULATE([Delay Reason ECRs], ALLSELECTED(ECR_Data[Delay_Reason]))
)
```

**Sort tables** (example):

``` DAX
Dim_Aging =
DATATABLE(
    "Aging Bucket", STRING,
    "Sort Order", INTEGER,
    { {"0–15 Days", 1}, {"16–30 Days", 2}, {"31–45 Days", 3}, {"46+ Days", 4} }
)

Dim_Risk =
DATATABLE(
    "Risk_Level", STRING,
    "Sort Order", INTEGER,
    { {"High", 1}, {"Medium", 2}, {"Low", 3} }
)
```


<img width="1418" height="800" alt="02_workflow_delay" src="https://github.com/user-attachments/assets/369086d5-039e-4887-bbea-e8edd69ba4eb" />
<img width="1422" height="797" alt="03_ecr_register" src="https://github.com/user-attachments/assets/790e32ba-79ba-442f-b8bb-b07ff9ce388e" />



**Conditional formatting** is driven by measures that return hex colours (for example `Status Background Color`, `Status Font Color`, `Risk Font Color`), so the logic lives in the model and not in individual visuals.

## 8. Key insights (from the sample data)

- **50 ECRs** in total: **29 open**, **7 overdue (14%)**, **16 high risk (32%)**.
- Average ECR age is **27.4 days**, and the on-time rate (open 30 days or fewer) is **62%**.
- **Design Review** has the highest average days open (**32.6**), and **Validation** holds the most ECRs (**12**).
- Program **C123-2** is the only program above the 30-day target (**30.6 days**).
- The top three delay reasons (**Plant feedback, Reviewer availability, Test report**) account for about **77%** of delayed ECRs.
- **Liftgate** and **Door Closure** carry roughly 70% of the annualized cost impact.
- **19 ECRs** have validation status "Not Started", and 8 of them are high risk.

## 9. Testing and validation

- KPIs were checked against the source Excel sheet:

| KPI | Excel check | Dashboard |
|---|---|---:|
| Total ECRs | `COUNTA` | 50 |
| Open ECRs | `COUNTIF(Status,"Open")` | 29 |
| Overdue ECRs | `COUNTIF(Status,"Overdue")` | 7 |
| Average Days Open | `AVERAGE(Days_Open)` | 27.44 |

- All slicers were tested one at a time against expected values.
- Testing found that the first version of the Overdue, Open, and High Risk measures ignored the Status and Risk slicers because a filter inside `CALCULATE` replaces an existing filter on the same column. They were rewritten with `KEEPFILTERS`.
- The first Pareto version showed 50 for every delay reason for the same reason, plus the fact that "None" was a text value and not a blank.

## 10. Limitations

- Synthetic data with only 50 records, so trends are illustrative.
- On-time is defined as 30 days or fewer since the ECR was opened (a fixed target), not against each ECR's own target date.
- Some stage and status combinations are not realistic (see section 5).
- Currency and units are assumed for presentation purposes.

## 11. Skills demonstrated

Power BI Desktop, Power Query, data modelling (star schema, sort dimensions), DAX (CALCULATE, KEEPFILTERS, iterators, variables, DATATABLE), KPI design, drill-through, custom tooltips, conditional formatting, slicer synchronization, dashboard design, data validation, engineering change management terminology.

## 12. Author

**Aishwarya Godbharale**, [www.linkedin.com/in/
aishwarya-godbharale-13ra9k9
Vanity URL name
]
