# Complete Excel Roadmap — Final Detailed Version (Exact HOW TO Style)

This roadmap follows the same detailed step-by-step HOW TO style you liked in Phase 7.

---

# Phase 1 — Excel Basics (All Important HOW TOs)

Based on beginner Excel learning.

---

# 1. How to Open Excel Workbook

1. Open Microsoft Excel  
2. Click:

```text
Blank Workbook
```

---

# 2. How to Enter Data

1. Click any cell  
2. Type data  
3. Press Enter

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

3. Press Enter

---

# 4. How to Insert Row

1. Right click row number  
2. Click:

```text
Insert
```

---

# 5. How to Insert Column

1. Right click column letter  
2. Click:

```text
Insert
```

---

# 6. How to Format Header

1. Select header row  
2. Press:

```text
Ctrl + B
```

3. Apply fill color

---

# 7. How to AutoFit Columns

1. Select columns  
2. Double click column border

---

# 8. How to Freeze Top Row

```text
View → Freeze Panes → Freeze Top Row
```

---

# 9. How to Sort Data

1. Select table  
2. Go to:

```text
Data → Sort A to Z
```

---

# 10. How to Filter Data

```text
Data → Filter
```

---

# 11. How to Use SUM

```excel
=SUM(B2:B10)
```

---

# 12. How to Use AVERAGE

```excel
=AVERAGE(B2:B10)
```

---

# 13. How to Use COUNT

```excel
=COUNT(B2:B10)
```

---

# 14. How to Use MAX / MIN

```excel
=MAX(B2:B10)
=MIN(B2:B10)
```

---

# 15. How to Convert Data to Table

1. Select data  
2. Press:

```text
Ctrl + T
```

3. Tick:

```text
My table has headers
```

4. OK

---

# Mini Project

Student Marks Tracker

---

# Phase 2 — Essential Excel for Data Analyst (All Important HOW TOs)

---

# 1. How to Use IF

```excel
=IF(C2>=40,"Pass","Fail")
```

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

# 7. How to Join Text

```excel
=A2&" "&B2
```

---

# 8. How to Use LEFT RIGHT MID

```excel
=LEFT(A2,3)
=RIGHT(A2,2)
=MID(A2,2,4)
```

---

# 9. How to Remove Spaces

```excel
=TRIM(A2)
```

---

# 10. How to Use TODAY

```excel
=TODAY()
```

---

# 11. How to Find Highest Overtime Employee

```excel
=INDEX(B2:B6,MATCH(MAX(G2:G6),G2:G6,0))
```

---

# Mini Project

Attendance + Salary + Overtime Report

---

# Phase 3 — Intermediate Excel (All Important HOW TOs)

---

# 1. How to Apply Conditional Formatting

1. Select range  
2. Go to:

```text
Home → Conditional Formatting
```

---

# 2. How to Highlight Duplicate Values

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

# 4. How to Create Dropdown List

1. Select cells  
2. Go to:

```text
Data → Data Validation
```

3. Choose:

```text
List
```

4. Enter:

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

Delimiter:

```text
Space
```

---

# 7. How to Create Named Range

1. Select cells  
2. Click Name Box  
3. Type:

```text
RegionList
```

---

# Mini Project

HR Employee Database Cleaner

---

# Phase 4 — Lookup Mastery (All Important HOW TOs)

---

# 1. How to Use VLOOKUP

```excel
=VLOOKUP(E2,A2:C10,2,FALSE)
```

---

# 2. How to Use Fixed Range VLOOKUP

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

Product Price Lookup System

---

# Phase 5 — Pivot Tables & Reports (All Important HOW TOs)

---

# 1. How to Create Pivot Table

1. Select data  
2. Go to:

```text
Insert → Pivot Table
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

# 3. How to Group Date by Month

1. Right click Date in Pivot  
2. Click:

```text
Group → Months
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

1. Click Pivot  
2. Go to:

```text
Insert → Slicer
```

3. Choose Region

---

# 8. How to Create Pivot Chart

```text
Insert → Pivot Chart
```

---

# Mini Project

Sales MIS Report

---

# Phase 6 — Dashboard Building (All Important HOW TOs)

---

# 1. How to Create Dashboard Sheet

Create new sheet:

```text
Dashboard
```

---

# 2. How to Add KPI Cards

Use formulas:

```excel
=SUM(G:G)
=COUNT(A:A)
=AVERAGE(G:G)
```

---

# 3. How to Add Monthly Sales Chart

Use Pivot + Column Chart

---

# 4. How to Add Region Chart

Use Pivot + Bar Chart

---

# 5. How to Add Slicer

```text
Insert → Slicer
```

Choose Region

---

# 6. How to Format Dashboard

- Align charts  
- Bold titles  
- Same colors  
- Remove clutter  
- Resize evenly

---

# Mini Project

Retail Sales Dashboard

---

# Phase 7 Advanced Excel — All Important HOW TOs

Based on your tutorial, here are the practical step-by-step actions.

---

# 1. How to Open Power Query

## If Data Already in Excel

1. Select any cell in data  
2. Go to:

```text
Data → From Table/Range
```

3. Power Query Editor opens.

---

# 2. How to Import CSV into Power Query

1. Go to:

```text
Data → From Text/CSV
```

2. Select file  
3. Click Import  
4. Click Transform Data

---

# 3. How to Remove Top Rows

1. In Power Query:

```text
Home → Remove Rows → Remove Top Rows
```

2. Enter number  
3. OK

---

# 4. How to Remove Blank Rows

```text
Home → Remove Rows → Remove Blank Rows
```

---

# 5. How to Remove Duplicates

1. Select column(s)  
2. Right click:

```text
Remove Duplicates
```

or

```text
Home → Remove Rows → Remove Duplicates
```

---

# 6. How to Split Column

1. Select column  
2. Go to:

```text
Transform → Split Column → By Delimiter
```

3. Choose delimiter like:

```text
Space / Comma / Dash
```

4. OK

---

# 7. How to Change Data Type

1. Select column  
2. Go to:

```text
Transform → Data Type
```

Choose:

- Date  
- Whole Number  
- Decimal  
- Currency  
- Text

---

# 8. How to Close & Load

After cleaning:

```text
Home → Close & Load
```

Loads result to Excel sheet.

---

# 9. How to Preserve Formatting After Refresh

1. Right-click loaded table  
2. Query Properties  
3. Tick:

```text
Preserve cell formatting on update
```

4. Untick:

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

Returns unique values.

---

# 12. How to Use FILTER

```excel
=FILTER(A2:D100,B2:B100="East","No Data")
```

Returns only East rows.

---

# 13. How to Use SORT

```excel
=SORT(A2:B100,2,-1)
```

Sort by 2nd column descending.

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

Combine text with commas.

---

# 16. How to Use Forecast Sheet

## Need Proper Data

| Date | Sales |
|------|------|
| 01-Jan-2026 | 120000 |
| 01-Feb-2026 | 150000 |

Even spacing required.

## Steps

1. Select date + sales columns  
2. Go to:

```text
Data → Forecast Sheet
```

3. Choose chart  
4. Set forecast end  
5. Create

---

# 17. How to Fix Forecast Error

If says uneven timeline:

Use monthly summary, not raw transactions.

Use real dates:

```text
01-Jan-2026
01-Feb-2026
```

---

# 18. How to Convert Jan/Feb Text to Real Dates

If A2 = Jan

```excel
=DATEVALUE("1-"&A2&"-2026")
```

Format as date.

---

# 19. How to Use Goal Seek

Example:

Need Sales = 100000

1. Formula in C2:

```excel
=A2*B2
```

2. Go to:

```text
Data → What-If Analysis → Goal Seek
```

3. Set Cell:

```text
C2
```

4. To Value:

```text
100000
```

5. By Changing Cell:

```text
A2
```

6. OK

---

# 20. How to Use Scenario Manager

1. Go to:

```text
Data → What-If Analysis → Scenario Manager
```

2. Click Add

---

# 21. How to Create Best Case Scenario

Scenario Name:

```text
Best Case
```

Changing cells:

```text
A2,B2
```

Values:

- A2 = 20  
- B2 = 7000

---

# 22. How to Create Worst Case

Changing cells:

```text
A2,B2
```

Values:

- A2 = 5  
- B2 = 4000

---

# 23. How to Create Scenario Summary Report

1. Scenario Manager  
2. Click Summary

Result Cell:

```text
C2
```

(Where formula output exists)

3. Choose:

```text
Scenario Summary
```

4. OK

---

# 24. How to Use Power Pivot (Basic)

1. Add tables to model:

```text
Power Pivot → Add to Data Model
```

2. Create relationships between tables.

---

# 25. How to Build Automated Monthly Report

1. Raw monthly file paste  
2. Power Query clean  
3. Refresh  
4. Pivot summaries  
5. Dashboard auto-updates

---

# Interview One-Liner

> I use Power Query, Forecasting, Goal Seek, Scenario Manager, and dynamic formulas to automate reporting and perform advanced Excel analysis.

# Phase 7 — Advanced Excel (All Important HOW TOs)

---

# 1. How to Open Power Query

```text
Data → From Table/Range
```

---

# 2. How to Import CSV into Power Query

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

Select column →

```text
Remove Duplicates
```

---

# 6. How to Split Column

```text
Transform → Split Column → By Delimiter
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

# 9. How to Refresh Query

```text
Data → Refresh All
```

---

# 10. How to Use UNIQUE

```excel
=UNIQUE(A2:A100)
```

---

# 11. How to Use FILTER

```excel
=FILTER(A2:D100,B2:B100="East","No Data")
```

---

# 12. How to Use SORT

```excel
=SORT(A2:B100,2,-1)
```

---

# 13. How to Use IFERROR

```excel
=IFERROR(VLOOKUP(E2,A:B,2,FALSE),"Not Found")
```

---

# 14. How to Use Forecast Sheet

1. Select Date + Sales  
2. Go to:

```text
Data → Forecast Sheet
```

---

# 15. How to Convert Jan Text to Real Date

```excel
=DATEVALUE("1-"&A2&"-2026")
```

---

# 16. How to Use Goal Seek

```text
Data → What-If Analysis → Goal Seek
```

Set C2 to 100000 by changing A2

---

# 17. How to Use Scenario Manager

```text
Data → What-If Analysis → Scenario Manager
```

---

# 18. How to Create Scenario Summary

Result cell:

```text
C2
```

---

# 19. How to Use Power Pivot

```text
Power Pivot → Add to Data Model
```

---

# Mini Project

Automated Monthly Reporting Tool

---

# Phase 8 — Real World Projects

---

# 1. Banking Dashboard

Loan approvals, branch performance, customer metrics

---

# 2. Ecommerce Analytics

Orders, returns, top products, customer trends

---

# 3. HR Attrition Dashboard

Employees left, department trends, tenure analysis

---

# 4. Finance Budget vs Actual

Planned vs spent analysis

---

# 5. Customer Churn Report

Customers lost, retention analysis

---

# Final Interview One-Liner

> I use Excel for cleaning data, formulas, lookups, Pivot reporting, dashboards, automation, forecasting, and business insights.