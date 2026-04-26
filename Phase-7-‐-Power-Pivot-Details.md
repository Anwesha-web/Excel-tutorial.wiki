# Phase 7 — How to Create Relationships Between Multiple Tables in Excel

This is an advanced Excel / Power Pivot skill.

Goal:

Use multiple tables like a database.

Example:

## Tables

### Sales Table

| Date | Product Code | Region Code | Qty | Sales |
|------|--------------|------------|----|------|
| 01-Jan | P101 | E01 | 2 | 50000 |

### Product Master

| Product Code | Product Name | Category |
|-------------|-------------|---------|
| P101 | Laptop | Electronics |

### Region Master

| Region Code | Region Name |
|------------|------------|
| E01 | East |

Then combine them for reporting.

---

# Why Relationships Matter

Without relationships:

Sales table only has codes:

```text
P101
E01
```

With relationships:

You can analyze by:

- Product Name  
- Category  
- Region Name  
- Sales by Category  
- Sales by Region

---

# Real Database Concept

```text
Sales = Transaction table
Product Master = Lookup table
Region Master = Lookup table
```

---

# Step-by-Step in Excel

# Step 1: Create Separate Tables in Excel

Make 3 sheets:

## Sheet1 = Sales

## Sheet2 = Product_Master

## Sheet3 = Region_Master

---

# Step 2: Convert Each to Excel Table

Select data in each sheet.

Press:

```text
Ctrl + T
```

Tick:

```text
My table has headers
```

Rename tables:

- tblSales  
- tblProduct  
- tblRegion

(Recommended)

---

# Step 3: Add Tables to Data Model

Click inside Sales table.

Go to:

```text
Power Pivot → Add to Data Model
```

Do same for:

- Product table  
- Region table

---

# If No Power Pivot Tab

Use:

```text
Insert → Pivot Table
```

Tick:

```text
Add this data to Data Model
```

for each table.

---

# Step 4: Open Relationships Window

Go to:

```text
Data → Relationships
```

Click:

```text
New
```

---

# Step 5: Create Product Relationship

## Table:

```text
tblSales
```

Column:

```text
Product Code
```

## Related Table:

```text
tblProduct
```

Related Column:

```text
Product Code
```

Click OK.

---

# Means

```text
Sales.Product Code ↔ Product_Master.Product Code
```

---

# Step 6: Create Region Relationship

## Table:

```text
tblSales
```

Column:

```text
Region Code
```

## Related Table:

```text
tblRegion
```

Related Column:

```text
Region Code
```

Click OK.

---

# Final Model

```text
tblSales ---> tblProduct
tblSales ---> tblRegion
```

---

# How to Analyze Together

# Create Pivot Table

Go to:

```text
Insert → Pivot Table
Use This Workbook's Data Model
```

---

# Now You Can Use Fields From All Tables

Rows:

```text
Region Name
```

Columns:

```text
Category
```

Values:

```text
Sum of Sales
```

---

# Example Output

| Region | Electronics | Furniture |
|------|------------|----------|
| East | 500000 | 120000 |
| West | 420000 | 90000 |

---

# Why Powerful

Without merging data manually, you can use multiple tables together.

---

# Real Company Example

## Sales table

Millions of rows.

## Product master

500 products.

## Region master

20 regions.

Relationships make reporting faster.

---

# Common Errors

## Duplicate Keys in Master Table

Product master should have unique Product Code.

Correct:

```text
P101 once only
```

---

## Wrong Data Types

Both columns should be same type:

Text ↔ Text

---

## Blank Keys

Avoid blanks.

---

# Interview Answer

> I use Excel Data Model / Power Pivot to create relationships between fact and dimension tables such as Sales, Product, and Region, enabling multi-table Pivot analysis.

---

# Easy Memory Trick

```text
Transaction Table = many rows
Master Table = lookup details
Relationship = common key
```

---

# If You Don't Have Power Pivot

You can still use:

```text
Power Query Merge
```

But relationships are more professional.

---

# Best Beginner Practice

Create:

Sales:

| Product Code | Sales |
|-------------|------|
| P101 | 50000 |

Product:

| Product Code | Product Name |
|-------------|-------------|
| P101 | Laptop |

Then relate and Pivot by Product Name.