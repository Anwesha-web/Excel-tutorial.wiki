# Phase 7: Advanced Excel

## Project: Automated Monthly Reporting Tool

This phase teaches advanced Excel skills used by Data Analysts to automate reporting, clean data faster, simulate scenarios, and handle dynamic datasets.

```text
Work smarter, faster, and with less manual effort
```

You already learned:

- Formulas  
- Lookups  
- Pivot Tables  
- Charts  
- Dashboards  

Now you’ll learn automation and advanced analysis.

---

# What You’ll Learn

## Core Topics

- Power Query  
- Power Pivot (intro)  
- Forecasting  
- What-If Analysis  
- Scenario Manager  
- Goal Seek  
- Advanced formulas:
  - UNIQUE
  - FILTER
  - SORT
  - TEXTJOIN
  - IFERROR
- Dynamic reports

---

# Real Business Scenario

Every month you receive raw sales files with:

- Duplicate rows  
- Wrong formatting  
- New products added  
- Need monthly report quickly  
- Management asks future forecast  
- Need best/worst case scenarios

You build an automated reporting tool.

---

# 1. Power Query (Most Important)

## What Is It?

Tool to import, clean, transform data automatically.

## Use Cases

- Remove duplicates  
- Change column names  
- Merge files  
- Split columns  
- Replace errors  
- Refresh monthly data

---

## Step-by-Step

### Import File

```text
Data → Get Data → From Workbook / CSV
```

### Clean Data

Use menu options:

- Remove Rows  
- Remove Duplicates  
- Split Column  
- Change Data Type

### Load Back to Excel

```text
Close & Load
```

---

## Why Powerful?

Next month new file comes:

```text
Refresh
```

and report updates.

---

# 2. Power Pivot (Intro)

## What Is It?

Create relationships between multiple tables.

Example:

- Sales table  
- Product master  
- Region master

Then analyze together.

---

## Basic Steps

```text
Data → Add to Data Model
```

Create relationships:

```text
Product Code ↔ Product Master
```

---

# 3. Forecasting

## Goal

Predict future sales.

---

## Steps

1. Select monthly sales data  
2. Go to:

```text
Data → Forecast Sheet
```

3. Choose Line chart  
4. Set forecast months  
5. Create

---

## Output

Future expected monthly sales trend.

---

# 4. What-If Analysis

## Goal

Test changes in inputs.

Example:

```text
If price increases by 10%, what profit?
```

---

## Steps

```text
Data → What-If Analysis
```

Options:

- Goal Seek  
- Scenario Manager  
- Data Table

---

# 5. Goal Seek

## Example

Need:

```text
Profit = 100000
```

Change Sales quantity automatically.

---

## Steps

```text
Data → What-If Analysis → Goal Seek
```

Set:

- Set cell = Profit  
- To value = 100000  
- By changing cell = Qty

---

# 6. Scenario Manager

## Example

Create scenarios:

- Best Case  
- Base Case  
- Worst Case

Inputs:

- Price  
- Qty  
- Cost

---

## Steps

```text
Data → What-If Analysis → Scenario Manager
```

Add multiple scenarios.

---

# 7. Advanced Formulas

## UNIQUE

Return distinct values.

```excel
=UNIQUE(A2:A100)
```

---

## FILTER

Return rows meeting condition.

```excel
=FILTER(A2:D100,D2:D100="East")
```

---

## SORT

Sort dynamically.

```excel
=SORT(A2:B100,2,-1)
```

---

## TEXTJOIN

Combine text.

```excel
=TEXTJOIN(", ",TRUE,A2:A5)
```

---

## IFERROR

Friendly error handling.

```excel
=IFERROR(VLOOKUP(E2,A:B,2,FALSE),"Not Found")
```

---

# 8. Build Automated Monthly Reporting Tool

## Sheet Structure

### Raw_Data

Paste monthly file.

### Clean_Data

Power Query output.

### Summary

Pivot Tables.

### Dashboard

Charts + KPIs.

### Forecast

Future sales.

---

# Nice Practice Questions

## Beginner

1. Remove duplicates using Power Query  
2. Create UNIQUE region list  
3. FILTER only East region rows

## Intermediate

4. Forecast next 3 months sales  
5. Create Goal Seek profit target  
6. Build Scenario Manager cases

## Analyst Style

7. Create refreshable monthly report  
8. Merge two files in Power Query  
9. Build dynamic top 10 product report  
10. Explain automation benefits

---

# Important Design Rules

## Automate Repetitive Work

Don’t clean manually every month.

## Use Dynamic Formulas

Avoid static copy-paste.

## Keep Source and Output Separate

Raw data vs reports.

---

# Interview Questions

## Why Power Query?

Automates data cleaning.

## Why Forecast Sheet?

Quick trend prediction.

## Why Goal Seek?

Find required input for target output.

## Why Scenario Manager?

Compare business cases.

---

# Real Company Use Cases

- Monthly MIS automation  
- Budget forecasting  
- Sales planning  
- Data cleanup pipelines  
- Multi-file consolidation

---

# Pro Tip

Advanced Excel = Time Saving + Better Decisions

---

# Next Phase

## Phase 8: Real World Data Analyst Projects

- Banking Dashboard  
- Ecommerce Analytics  
- HR Attrition Dashboard  
- Finance Budget vs Actual  
- Customer Churn Report