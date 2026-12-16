# Sales & Distribution Attendance Dashboard (Power BI)

An interactive 4-page Power BI dashboard that tracks **attendance, punctuality and comp-off usage** for a Sales and Distribution team. It is built from three Excel trackers laid out like real-world HR sheets (wide, one column per day), which Power Query unpivots into a clean star schema.

> **Note:** All data is **synthetic**. The 50 employee names and every attendance, login and comp-off record were generated for this project. No real people or company data are used.

---

## Dashboard Preview

### 1. Executive Overview
<p align="center">
  <img src="images/Overview.png" alt="Executive Overview" width="95%">
</p>

### 2. Attendance Analysis
<p align="center">
  <img src="images/Attendance.png" alt="Attendance Analysis" width="95%">
</p>

### 3. Punctuality
<p align="center">
  <img src="images/Punctuality.png" alt="Punctuality" width="95%">
</p>

### 4. Comp-Off Tracker
<p align="center">
  <img src="images/Comp-Off.png" alt="Comp-Off Tracker" width="95%">
</p>

---

## Project Overview

| Item | Detail |
|---|---|
| Process | Sales and Distribution |
| Employees | 50 (synthetic names) |
| Period | January to November 2026 |
| Tool | Power BI Desktop |
| Data prep | Power Query (M) |
| Calculations | DAX |
| Source files | 3 Excel workbooks |

### Business questions the dashboard answers
- What is the attendance and absenteeism rate, and how does it trend by month?
- Which leave types (planned, sick, unplanned, bereavement) drive absence?
- Which employees and weekdays have the most leave?
- How punctual is the team: on time, within grace time, or beyond grace time (approved or not)?
- What are the main reasons for late logins, and which shift or weekday is worst?
- How many comp-offs were earned, used, left unused or expired, and which ones expire soon?

---

## Dashboard Pages

| Page | What it shows | Main visuals |
|---|---|---|
| **Executive Overview** | Headline KPIs and monthly trend | KPI cards, area chart, donut, gauge vs 95% target, month tile slicer |
| **Attendance Analysis** | Daily attendance status and leave patterns | Colour-coded heatmap matrix (employee by day), stacked area chart, treemap, column chart |
| **Punctuality** | Login timing and grace-time breaches | 100% stacked columns, scatter chart, decomposition tree, bar chart, KPI card |
| **Comp-Off Tracker** | Comp-offs earned, used and expiring | KPI card, funnel, clustered bar, line chart, expiry table |

### Features
- Custom **dark teal and gold** theme with rounded cards and consistent spacing
- Colour-coded attendance heatmap driven by a DAX colour measure (P, PL, SL, UPL, CO, BL, HO)
- **Icon navigation rail** with an expandable page menu built using bookmarks and buttons
- Conditional formatting, Top N filters, synced slicers and controlled visual interactions
- Decomposition tree for drilling into late logins by shift, weekday and reason

---

## Data Source Files

| File | Mirrors | Layout |
|---|---|---|
| `Sales_Distribution_Attendance_Tracker.xlsx` | Monthly attendance sheet | One tab per month (`Jan '26` to `Nov '26`), one column per day, status codes |
| `Sales_Distribution_Late_Attendance_Tracker.xlsx` | Late attendance tracker | One tab per month, a block of Shift, Status, Early Login, Early Logout and Reason per day |
| `Sales_Distribution_Comp_Off_Tracker.xlsx` | Comp-off tracker | One row per agent, a 3-column block per comp-off event |

### Attendance status codes

| Code | Meaning |
|---|---|
| P | Present |
| PL | Planned Leave |
| SL | Sick Leave |
| UPL | Unplanned Leave |
| BL | Bereavement Leave |
| CO | Comp Off |
| WO | Weekly Off |
| HO | Holiday |

### Login status categories
`On Time`, `Within Grace Time`, `Beyond Grace Time (NA)` (not approved), `Beyond Grace Time (A)` (approved)

---

## Data Model

Star schema with three fact tables and three dimensions.

```
Dim_Employee (Name) ─┬─< Fact_Attendance
                     ├─< Fact_Login
                     └─< Fact_CompOff

Dim_Date (Date) ─────┬─< Fact_Attendance[Date]
                     ├─< Fact_Login[Date]
                     ├─< Fact_CompOff[Worked_Date]        (active)
                     └─< Fact_CompOff[Comp_Off_Used_Date] (inactive, used via USERELATIONSHIP)

Dim_Status (Status) ──< Fact_Attendance[Status]
```

| Table | Type | Notes |
|---|---|---|
| `Fact_Attendance` | Fact | One row per employee per day with a status code |
| `Fact_Login` | Fact | One row per employee per working day, with login status and reason |
| `Fact_CompOff` | Fact | One row per comp-off earned, with used date and final status |
| `Dim_Employee` | Dimension | Distinct employees |
| `Dim_Date` | Dimension | Calendar table (marked as date table) |
| `Dim_Status` | Dimension | Status code descriptions |
| `_Measures` | Measure table | All DAX measures |

---

## Power Query (M) Approach

The source sheets are wide, so each one is transformed into a long, analysis-ready table:

1. **Attendance tracker:** reads every monthly sheet, promotes the header row, unpivots the day columns, then builds the date from the sheet name and the day number. All months are appended.
2. **Late attendance tracker:** transposes each sheet, fills the date down across each day block, renames columns to employee names, unpivots, then pivots the field names (Shift, Status, Early Login, Early Logout, Reason) back into columns.
3. **Comp-off tracker:** transposes the sheet, tags every 3-column block, then joins worked status, used status and used date back together per employee and event.

A comp-off is classed as **Expired** when it is unused 90 days after the worked date.

---

## Key DAX Measures

```DAX
Present Days = CALCULATE ( COUNTROWS ( Fact_Attendance ), Fact_Attendance[Status] = "P", Dim_Date[Is_Working_Day] = 1 )
Working Days = CALCULATE ( COUNTROWS ( Fact_Attendance ), Dim_Date[Is_Working_Day] = 1 )
Attendance % = DIVIDE ( [Present Days], [Working Days] )
Absenteeism % = 1 - [Attendance %]

Leave Days = CALCULATE ( COUNTROWS ( Fact_Attendance ), Fact_Attendance[Status] IN { "PL", "SL", "UPL", "BL" } )
Unplanned Leave = CALCULATE ( COUNTROWS ( Fact_Attendance ), Fact_Attendance[Status] = "UPL" )

Logins = COUNTROWS ( FILTER ( Fact_Login, NOT ISBLANK ( Fact_Login[Status] ) ) )
On Time % = DIVIDE ( [On Time], [Logins] )
Beyond Grace = [Beyond Grace NA] + [Beyond Grace A]
Repeat Offenders = COUNTROWS ( FILTER ( VALUES ( Dim_Employee[Name] ), [Beyond Grace NA] >= 5 ) )

Comp Off Earned = COUNTROWS ( Fact_CompOff )
Comp Off Used = CALCULATE ( COUNTROWS ( Fact_CompOff ), Fact_CompOff[CompOff_Final] = "Used" )
Comp Off Utilisation % = DIVIDE ( [Comp Off Used], [Comp Off Earned] )

Status Colour =
VAR s = SELECTEDVALUE ( Fact_Attendance[Status] )
VAR d = SELECTEDVALUE ( Dim_Date[Day No] )
RETURN
    SWITCH ( TRUE (),
        s = "P", "#34D399", s = "PL", "#FBBF24", s = "SL", "#F472B6",
        s = "UPL", "#F87171", s = "CO", "#38BDF8", s = "BL", "#A78BFA",
        s = "HO", "#64748B", ISBLANK ( s ) && d >= 6, "#64748B", "#14393E" )
```

---

## Theme

| Use | Colour |
|---|---|
| Wallpaper / rail | `#030E10` |
| Page background | `#06181B` |
| Card background | `#0D2A2E` |
| Card border | `#1B4A50` |
| Accent (gold) | `#F2C14E` |
| Accent (teal) | `#14B8A6` |
| Title text | `#EAF6F5` |
| Muted text | `#8FB4B7` |

---

## How to Run

1. **Download or clone** this repository.
2. Keep the three Excel files together in one folder. This project uses `C:\Users\user\OneDrive\Documents\Attendance`.
3. Open `Sales_Distribution_Attendance_Dashboard.pbix` in **Power BI Desktop**.
4. If the file paths differ on your computer, go to **Home → Transform data → Data source settings → Change Source**, and point each of the three queries to your folder.
5. Click **Refresh**.
6. In Power BI Desktop, hold **Ctrl** and click to use buttons and bookmarks (or publish to the Power BI service and click normally).

---

## Repository Structure

```
.
├── Sales_Distribution_Attendance_Dashboard.pbix
├── data/
│   ├── Sales_Distribution_Attendance_Tracker.xlsx
│   ├── Sales_Distribution_Late_Attendance_Tracker.xlsx
│   └── Sales_Distribution_Comp_Off_Tracker.xlsx
├── images/
│   ├── Overview.png
│   ├── Attendance.png
│   ├── Punctuality.png
│   └── Comp-Off.png
└── README.md
```

> If you move the Excel files into `data/`, update the data source paths as described in **How to Run**.

---

## Skills Demonstrated
- Data modelling (star schema, active and inactive relationships)
- Power Query transformations (unpivot, transpose, pivot, append, merge)
- DAX (time intelligence, `CALCULATE`, `SWITCH`, `USERELATIONSHIP`, dynamic colour measures)
- Dashboard design (custom theme, layout grid, conditional formatting, bookmark-based navigation)
- Turning HR-style Excel trackers into a reporting solution

---

## Author

**Harshitha Guntha**
LinkedIn: [linkedin.com/in/harshitha-guntha-4761932b2](https://www.linkedin.com/in/harshitha-guntha-4761932b2)
