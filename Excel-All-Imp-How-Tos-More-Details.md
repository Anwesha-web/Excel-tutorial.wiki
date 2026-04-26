# Excel for Data Analyst — Complete Master Roadmap (All Phases in One Detailed Markdown)

This roadmap is built in the same **HOW TO + Examples + Real Use Case** style you requested.

---

# Phase 1 — Excel Basics (Foundation)

---

# 1. How to Open Workbook

1. Open Excel  
2. Click:

```text
Blank Workbook
```

---

# 2. How to Enter Data

1. Click any cell  
2. Type value  
3. Press Enter

Example:

| Name | Sales |
|------|------|
| Rahul | 5000 |

---

# 3. How to Rename Sheet

1. Double click:

```text
Sheet1
```

2. Type:

```text
Sales_Data
```

---

# 4. How to Format Header

1. Select header row  
2. Press:

```text
Ctrl + B
```

3. Fill color

---

# 5. How to AutoFit Column Width

Select columns → Double click border.

---

# 6. How to Freeze Top Row

```text
View → Freeze Panes → Freeze Top Row
```

---

# 7. How to Sort Data

```text
Data → Sort A to Z
```

---

# 8. How to Filter Data

```text
Data → Filter
```

---

# 9. How to Use SUM

```excel
=SUM(B2:B10)
```

---

# 10. How to Use AVERAGE

```excel
=AVERAGE(B2:B10)
```

---

# 11. How to Use COUNT

```excel
=COUNT(B2:B10)
```

---

# 12. How to Use MAX / MIN

```excel
=MAX(B2:B10)
=MIN(B2:B10)
```

---

# 13. How to Convert Data to Table

1. Select data  
2. Press:

```text
Ctrl + T
```

3. Tick headers

Why use:

- Filters  
- Auto formulas  
- Better formatting

---

# Mini Project

Student Marks Tracker

---

# Phase 2 — Essential Excel for Data Analyst

---

# 1. How to Use IF

```excel
=IF(C2>=40,"Pass","Fail")
```

Example:

Marks 55 = Pass

---

# 2. How to Use Nested IF

```excel
=IF(C2>=80,"A",IF(C2>=60,"B","C"))
```

---

# 3. How to Use SUMIF

```excel
=SUMIF(A:A,"East",B:B)
```

Meaning:

Sum sales where region = East

---

# 4. How to Use COUNTIF

```excel
=COUNTIF(A:A,"East")
```

---

# 5. How to Use SUMIFS

```excel
=SUMIFS(C:C,A:A,"East",B:B,"Laptop")
```

---

# 6. How to Use COUNTIFS

```excel
=COUNTIFS(A:A,"East",C:C,">1000")
```

---

# 7. How to Use LEFT RIGHT MID

```excel
=LEFT(A2,3)
=RIGHT(A2,2)
=MID(A2,2,4)
```

---

# 8. How to Remove Spaces

```excel
=TRIM(A2)
```

---

# 9. How to Join Text

```excel
=A2&" "&B2
```

---

# 10. How to Use TODAY

```excel
=TODAY()
```

---

# 11. How to Find Highest Overtime Employee

Assume:

- Name = B2:B6  
- OT Hours = G2:G6

```excel
=INDEX(B2:B6,MATCH(MAX(G2:G6),G2:G6,0))
```

---

# Mini Project

Attendance + Salary Report

---

# Phase 3 — Intermediate Excel

---

# 1. How to Apply Conditional Formatting

1. Select range  
2. Home →

```text
Conditional Formatting
```

3. Choose rule

Example:

Highlight > 10000

---

# 2. How to Highlight Duplicates

```text
Conditional Formatting → Duplicate Values
```

---

# 3. How to Highlight Inactive Employees

Use formula rule:

```excel
=$F2="Inactive"
```

---

# 4. How to Create Dropdown

1. Select cells  
2. Data →

```text
Data Validation
```

3. Choose List

```text
East,West,North,South
```

---

# 5. How to Remove Duplicates

```text
Data → Remove Duplicates
```

---

# 6. How to Split Full Name

```text
Data → Text to Columns
```

Delimiter = Space

---

# 7. How to Create Named Range

Select cells → Name Box → type:

```text
RegionList
```

---

# Mini Project

HR Employee Cleaner

---

# Phase 4 — Lookup Mastery

---

# 1. How to Use VLOOKUP

```excel
=VLOOKUP(E2,A2:C10,2,FALSE)
```

---

# 2. How to Use Fixed Range

```excel
=VLOOKUP(E2,$A$2:$C$10,2,FALSE)
```

---

# 3. How to Use XLOOKUP

```excel
=XLOOKUP(E2,A2:A10,B2:B10,"Not Found")
```

---

# 4. How to Use INDEX MATCH

```excel
=INDEX(B2:B10,MATCH(E2,A2:A10,0))
```

---

# 5. How to Return Full Row

```excel
=XLOOKUP(E2,A2:A10,B2:D10)
```

---

# 6. How to Return Not Found

```excel
=IFERROR(INDEX(B2:B10,MATCH(E2,A2:A10,0)),"Not Found")
```

---

# Mini Project

Product Price Lookup

---

# Phase 5 — Pivot Tables & Reports

---

# 1. How to Create Pivot Table

1. Select data  
2. Insert →

```text
Pivot Table
```

---

# 2. How to Show Monthly Sales

Rows:

```text
Date
```

Values:

```text
Sum of Sales
```

---

# 3. How to Group by Month

Right click date →

```text
Group → Months
```

If web Excel:

Use helper formula:

```excel
=TEXT(A2,"mmm")
```

---

# 4. How to Find Highest Sales Month

Sort Sum of Sales descending.

---

# 5. How to Count Orders by Region

Rows:

```text
Region
```

Values:

```text
Count of Date
```

---

# 6. How to Average Sales by Region

Rows:

```text
Region
```

Values:

```text
Average of Sales
```

---

# 7. How to Add Slicer

Click Pivot →

```text
Insert → Slicer
```

Choose Region

---

# 8. How to Create Pivot Chart

```text
Insert → Pivot Chart
```

---

# Mini Project

Sales MIS Report

---

# Phase 6 — Dashboard Building

---

# 1. What Is Dashboard

One page summary for management.

Example:

- Total Sales  
- Orders  
- Trend  
- Region Performance

---

# 2. How to Create Dashboard Sheet

Create new sheet:

```text
Dashboard
```

---

# 3. How to Add KPI Cards

```excel
=SUM(G:G)
=COUNT(A:A)
=AVERAGE(G:G)
```

Use big bold formatted cells.

---

# 4. How to Add Charts

Use Pivot Tables → Insert charts.

---

# 5. How to Add Slicer

```text
Insert → Slicer
```

---

# 6. How to Design Professionally

- Align objects  
- Same colors  
- Remove clutter  
- Clear titles

---

# Mini Project

Retail Sales Dashboard

---

# Phase 7 — Advanced Excel

---

# 1. How to Open Power Query

If data already in Excel:

1. Select any cell  
2. Go to:

```text
Data → From Table/Range
```

3. Power Query Editor opens.

---

# 2. How to Import CSV

```text
Data → From Text/CSV
```

Select file → Import → Transform Data

---

# 3. How to Remove Top Rows

```text
Home → Remove Rows → Remove Top Rows
```

---

# 4. How to Remove Blank Rows

```text
Home → Remove Rows → Remove Blank Rows
```

---

# 5. How to Remove Duplicates

Select columns → Right click:

```text
Remove Duplicates
```

---

# 6. How to Split Column

```text
Transform → Split Column → By Delimiter
```

Choose:

```text
Space / Comma / Dash
```

---

# 7. How to Change Data Type

Choose:

- Date  
- Whole Number  
- Decimal  
- Currency  
- Text

---

# 8. How to Close & Load

```text
Home → Close & Load
```

---

# 9. How to Preserve Formatting After Refresh

Right-click loaded table → Query Properties

Tick:

```text
Preserve cell formatting on update
```

Untick:

```text
Adjust column width on refresh
```

---

# 10. How to Refresh Query

```text
Data → Refresh All
```

---

# 11. How to Use UNIQUE

```excel
=UNIQUE(A2:A100)
```

---

# 12. How to Use FILTER

```excel
=FILTER(A2:D100,B2:B100="East","No Data")
```

---

# 13. How to Use SORT

```excel
=SORT(A2:B100,2,-1)
```

---

# 14. How to Use IFERROR

```excel
=IFERROR(VLOOKUP(E2,A:B,2,FALSE),"Not Found")
```

---

# 15. How to Use TEXTJOIN

```excel
=TEXTJOIN(", ",TRUE,A2:A5)
```

---

# 16. How to Use Forecast Sheet

Need proper monthly dates:

| Date | Sales |
|------|------|
| 01-Jan-2026 | 120000 |
| 01-Feb-2026 | 150000 |

Steps:

1. Select data  
2. Data →

```text
Forecast Sheet
```

3. Choose chart  
4. Create

---

# 17. How to Fix Forecast Error

Use regular monthly dates, not random transactions.

---

# 18. How to Convert Jan to Real Date

```excel
=DATEVALUE("1-"&A2&"-2026")
```

---

# 19. How to Use Goal Seek

Need Sales = 100000

Formula:

```excel
=A2*B2
```

Then:

```text
Data → What-If Analysis → Goal Seek
```

Set Cell:

```text
C2
```

To Value:

```text
100000
```

By Changing Cell:

```text
A2
```

---

# 20. How to Use Scenario Manager

```text
Data → What-If Analysis → Scenario Manager
```

---

# 21. Best Case Scenario

Changing cells:

```text
A2,B2
```

Values:

- 20  
- 7000

---

# 22. Worst Case Scenario

Values:

- 5  
- 4000

---

# 23. Scenario Summary Report

Result cell:

```text
C2
```

---

# 24. How to Use Power Pivot

```text
Power Pivot → Add to Data Model
```

---

# 25. Automated Monthly Report Flow

1. Paste raw file  
2. Power Query clean  
3. Refresh  
4. Pivot summaries  
5. Dashboard updates

---

# Phase 8 — Real World Projects

---

# 1. Banking Dashboard

Branch KPI, approvals, customers

---

# 2. Ecommerce Analytics

Orders, returns, revenue, top products

---

# 3. HR Attrition Dashboard

Employee exits, departments, tenure

---

# 4. Finance Budget vs Actual

Planned vs spent

---

# 5. Customer Churn Report

Retention vs lost customers

---

# Final Interview One-Liner

> I use Excel for cleaning data, formulas, reporting, dashboards, forecasting, automation, and business insights.