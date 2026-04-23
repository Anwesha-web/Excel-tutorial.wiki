# Phase 3: Intermediate Excel (Must Know)

## Project: HR Employee Database Cleaner

This phase teaches the most important **real office Excel skills** used by Data Analysts for cleaning messy HR data and making it reporting-ready.

---

# What You’ll Learn

## Core Topics

- Tables (`Ctrl + T`)
- Conditional Formatting
- Data Validation Dropdowns
- Remove Duplicates
- Text to Columns
- Named Ranges

---

# Real Business Scenario

HR shared an employee file with problems:

- Duplicate employee records  
- Inconsistent department names  
- Full names combined in one column  
- Missing dropdown controls  
- Hard-to-read messy sheet  

Your job is to clean and standardize the file.

---

# Project Dataset

| Emp ID | Full Name | Dept | City | Salary | Status |
|-------|-----------|------|------|-------|-------|
| E101 | Rahul Sharma | IT | Kolkata | 45000 | Active |
| E102 | Priya Das | HR | Mumbai | 42000 | Active |
| E103 | Amit Roy | it | Pune | 47000 | Active |
| E104 | Neha Sen | Finance | Delhi | 46000 | Inactive |
| E103 | Amit Roy | IT | Pune | 47000 | Active |
| E105 | Karan Paul | Sales | Chennai | 39000 | Active |

Notice:
- Duplicate Emp ID = `E103`
- Dept values inconsistent (`IT`, `it`)

---

# 1. Convert to Table

## Steps

1. Select data range  
2. Press:

```text
Ctrl + T
```

3. Tick:

```text
My table has headers
```

---

# Benefits

- Auto filters  
- Better formatting  
- Dynamic ranges  
- Easier formulas

---

# 2. Conditional Formatting

## Goal:

Highlight salary below 40000

## Steps

1. Select Salary column  
2. Home → Conditional Formatting  
3. Highlight Cells Rules → Less Than  
4. Enter:

```text
40000
```

---

# Use Cases

- Low salary alerts  
- Duplicate IDs  
- Missing values  
- Top performers

---

# 3. Data Validation Dropdown

## Goal:

Allow only valid departments.

## Department List

```text
IT
HR
Finance
Sales
Operations
```

## Steps

1. Select Dept column  
2. Data → Data Validation  
3. Allow = List  
4. Source:

```text
IT,HR,Finance,Sales,Operations
```

---

# Why Important?

Prevents users entering:

```text
iit
hrr
fin
```

---

# 4. Remove Duplicates

## Goal:

Remove duplicate Emp ID rows.

## Steps

1. Select table  
2. Data → Remove Duplicates  
3. Select column:

```text
Emp ID
```

4. OK

---

# Result

Duplicate `E103` removed.

---

# 5. Text to Columns

## Goal:

Split Full Name into First Name + Last Name

Example:

```text
Rahul Sharma
```

---

## Steps

1. Select Full Name column  
2. Data → Text to Columns  
3. Delimited  
4. Space  
5. Finish

---

# Output

| First Name | Last Name |
|-----------|----------|
| Rahul | Sharma |

---

# 6. Named Ranges

## Goal:

Create named range for department list.

Select list cells and name:

```text
DeptList
```

Then Data Validation source:

```excel
=DeptList
```

---

# Why Useful?

Reusable dropdowns and cleaner formulas.

---

# Final Clean Output

| Emp ID | First Name | Last Name | Dept | City | Salary | Status |
|-------|------------|----------|------|------|-------|-------|
| E101 | Rahul | Sharma | IT | Kolkata | 45000 | Active |
| E102 | Priya | Das | HR | Mumbai | 42000 | Active |
| E103 | Amit | Roy | IT | Pune | 47000 | Active |
| E104 | Neha | Sen | Finance | Delhi | 46000 | Inactive |
| E105 | Karan | Paul | Sales | Chennai | 39000 | Active |

---

# Nice Practice Questions

## Basic

1. Convert dataset to table  
2. Highlight salary > 45000  
3. Create dropdown for Status (`Active,Inactive`)  
4. Remove duplicate Emp IDs

## Intermediate

5. Split City-State if combined text  
6. Highlight duplicate names  
7. Create named range for City list  
8. Highlight inactive employees in red

## Analyst Style

9. Count Active employees  
10. Find average salary by Dept  
11. Which city has most employees?  
12. Standardize all Dept values to uppercase

---

# Example Formulas

## Count Active Employees

```excel
=COUNTIF(G2:G6,"Active")
```

## Average Salary

```excel
=AVERAGE(F2:F6)
```

## Convert dept to uppercase

```excel
=UPPER(D2)
```

---

# Interview Questions

## Why use Tables?

Dynamic structured data.

## Why Data Validation?

Prevents wrong manual entries.

## Why Remove Duplicates?

Ensures data accuracy.

## Why Conditional Formatting?

Quick visual insights.

---

# Real Company Use Cases

- HR master data cleaning  
- Payroll prep  
- Joining tracker cleanup  
- Employee reporting files  
- MIS source data preparation

---

# Next Phase

## Phase 4: Lookup Mastery

- VLOOKUP  
- HLOOKUP  
- XLOOKUP  
- INDEX + MATCH  

## Project:
Product Price Lookup System