# Phase 5: Pivot Tables & Reports

## Project: Sales Summary MIS Report

This phase teaches one of the most powerful Excel skills for Data Analysts:

```text
Turn raw data into management reports in minutes
```

Using:

- Pivot Tables  
- Pivot Charts  
- Group by Month / Year  
- Top N Analysis  
- Slicers  
- MIS Reporting

---

# What You’ll Learn

## Core Topics

- Pivot Table creation  
- Sum / Count / Average  
- Rows / Columns / Values / Filters  
- Group dates by Month / Quarter / Year  
- Top 5 / Top 10 analysis  
- Pivot Charts  
- Slicers for interactivity

---

# Real Business Scenario

Management asks:

- Monthly sales trend  
- Top products  
- Region performance  
- Sales by category  
- Best salesperson  
- Quick filters by month / region

You receive raw sales data and must create an MIS report.

---

# Sample Raw Data

| Date | Region | Salesperson | Product | Category | Qty | Sales |
|------|--------|------------|--------|----------|----|------|
| 05-Jan-2026 | East | Rahul | Laptop | Electronics | 2 | 110000 |
| 08-Jan-2026 | West | Priya | Phone | Electronics | 3 | 90000 |
| 15-Feb-2026 | North | Amit | Chair | Furniture | 5 | 25000 |
| 21-Feb-2026 | East | Neha | Table | Furniture | 2 | 18000 |
| 10-Mar-2026 | South | Karan | Monitor | Electronics | 4 | 48000 |

---

# 1. Create Pivot Table

## Steps

1. Select data  
2. Insert → Pivot Table  
3. New Worksheet  
4. OK

---

# 2. Monthly Sales Report

## Drag Fields

### Rows:

```text
Date
```

### Values:

```text
Sales (Sum)
```

Then right click Date:

```text
Group → Months
```

---

# Output Example

| Month | Total Sales |
|------|------------|
| Jan | 200000 |
| Feb | 43000 |
| Mar | 48000 |

---

# 3. Sales by Region

## Rows:

```text
Region
```

## Values:

```text
Sales
```

---

# Output

| Region | Sales |
|------|------|
| East | 128000 |
| West | 90000 |
| North | 25000 |
| South | 48000 |

---

# 4. Top Products

## Rows:

```text
Product
```

## Values:

```text
Sales
```

Apply:

```text
Value Filters → Top 3
```

---

# 5. Count Orders

Use `Date` or Product in Values as:

```text
Count
```

---

# 6. Average Sale Value

Values:

```text
Average of Sales
```

---

# 7. Pivot Chart

Insert:

```text
Column Chart / Line Chart
```

For monthly trend.

---

# 8. Slicers

Insert Slicer for:

- Region  
- Category  
- Salesperson

One click filtering.

---

# Nice Practice Questions

## Beginner

1. Create total sales by region  
2. Count orders by salesperson  
3. Average sales by category

## Intermediate

4. Group dates by month  
5. Top 3 products by sales  
6. Region-wise quantity sold

## Analyst Style

7. Create dashboard with slicers  
8. Which month highest sales?  
9. Which region lowest sales?  
10. Compare Electronics vs Furniture sales

---

# Important Concepts

## Rows Area

How to group data.

## Columns Area

Side-by-side categories.

## Values Area

Math results:

- Sum  
- Count  
- Average

## Filters

Global filter.

---

# Interview Questions

## Why Pivot Table?

Fast summarization without formulas.

## Why Slicers?

Interactive reporting.

## Why Group Dates?

Monthly / yearly trend analysis.

---

# Real Company Use Cases

- Monthly MIS reports  
- Revenue dashboards  
- Regional performance  
- Product analysis  
- Management reporting

---

# Pro Tip

Always convert raw data to Table first:

```text
Ctrl + T
```

Then create Pivot.

---

# Next Phase

## Phase 6: Dashboard Building

- KPI Cards  
- Charts  
- Dynamic Reports  
- Interactive Filters  
- Executive Dashboard Design

## Project:
Retail Sales Dashboard