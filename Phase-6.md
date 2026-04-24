# Phase 6: Dashboard Building

## Project: Retail Sales Dashboard

This phase teaches one of the most valuable Excel skills for a Data Analyst:

```text
Convert reports into management-ready dashboards
```

You already learned:

- Formulas  
- Lookups  
- Pivot Tables  
- Charts  
- Slicers  

Now you’ll combine them into one professional reporting page.

---

# What You’ll Learn

## Core Topics

- Dashboard planning  
- KPI Cards (basic)  
- Charts for storytelling  
- Dynamic reports using Pivot Tables  
- Interactive filters using slicers  
- Layout & formatting  
- Executive summary design

---

# What Is a Dashboard?

A dashboard is:

```text
One sheet showing key business insights quickly
```

Example:

- Total Sales  
- Orders Count  
- Avg Order Value  
- Monthly Trend  
- Region Performance  
- Top Products

---

# Real Business Scenario

Management asks:

- How are sales performing?  
- Which region is best?  
- Monthly trend?  
- Top salesperson?  
- Can we filter by region instantly?

You build one dashboard instead of many reports.

---

# Dashboard Components

## 1. KPI Cards

Show headline numbers:

- Total Sales  
- Total Orders  
- Avg Sales  
- Best Region

---

## 2. Charts

Use:

- Column chart → monthly trend  
- Bar chart → region comparison  
- Pie chart → category share

---

## 3. Pivot Tables

Backend summaries feeding charts.

---

## 4. Slicers

Buttons like:

```text
East | West | North | South
```

---

# Beginner Dashboard Layout

```text
TITLE

KPI KPI KPI KPI

Monthly Sales Chart

Region Chart     Top Products

Slicer
```

---

# Step-by-Step Dashboard Build

## Step 1: Prepare Raw Data

Your source data should have columns like:

- Date  
- Region  
- Product  
- Salesperson  
- Qty  
- Sales

Convert to table:

```text
Ctrl + T
```

---

## Step 2: Create Pivot Tables

Create separate Pivot Tables for:

### Monthly Sales

Rows:

```text
Month
```

Values:

```text
Sum of Sales
```

### Region Sales

Rows:

```text
Region
```

Values:

```text
Sum of Sales
```

### Top Products

Rows:

```text
Product
```

Values:

```text
Sum of Sales
```

Sort descending.

---

## Step 3: Insert Charts

Create charts from pivots.

### Monthly Trend

Insert:

```text
Column Chart
```

### Region Comparison

Insert:

```text
Bar Chart
```

### Category Share

Insert:

```text
Pie Chart
```

---

## Step 4: Create Dashboard Sheet

Add new sheet:

```text
Dashboard
```

Move charts to this sheet.

---

## Step 5: Add KPI Cards

At top of dashboard add:

```text
Total Sales
Total Orders
Avg Sale
Top Region
```

Use formulas or pivot values.

Example:

```excel
=SUM(SalesColumn)
=COUNT(DateColumn)
=AVERAGE(SalesColumn)
```

---

## Step 6: Add Slicer

Click Pivot Table:

```text
Insert → Slicer
```

Choose:

```text
Region
```

Now clicking East / West filters dashboard.

---

## Step 7: Format Professionally

- Bold headings  
- Same color theme  
- Align charts  
- Remove clutter  
- Resize objects evenly

---

## Step 8: Final Dashboard Check

Ask:

```text
Can a manager understand this in 10 seconds?
```

If yes = good dashboard.

---

# Nice Practice Questions

## Beginner

1. Create dashboard title  
2. Add Total Sales card  
3. Add Orders Count card  
4. Add Monthly Sales chart

## Intermediate

5. Add Region performance chart  
6. Add Top Product table  
7. Add slicer for Region

## Analyst Style

8. Build one-page executive dashboard  
9. Make it clean and readable  
10. Explain dashboard insights

---

# Important Design Rules

## Keep Clean

Avoid clutter.

## Use White Space

Spacing improves readability.

## Use Consistent Colors

Same theme across charts/cards.

## Show Only Important Metrics

Do not dump raw data.

---

# Interview Questions

## What is KPI?

Key Performance Indicator.

## Why dashboards?

Quick decision-making.

## Why slicers?

Interactive filtering.

## Why Pivot backend?

Fast dynamic summaries.

---

# Real Company Use Cases

- Sales dashboard  
- HR dashboard  
- Finance dashboard  
- Operations dashboard  
- Customer support dashboard

---

# Pro Tip

Dashboard = Storytelling + Numbers

Not just charts.

---

# Next Phase

## Phase 7: Advanced Excel

- Power Query  
- Power Pivot  
- Forecasting  
- What-if Analysis  
- Scenario Manager  
- UNIQUE / FILTER / SORT

## Project:

Automated Monthly Reporting Tool