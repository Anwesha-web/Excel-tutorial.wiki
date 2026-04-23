# Phase 3 Practice File – Solutions

## File:
`Phase3_Intermediate_Excel_Project.xlsx`

Project: **HR Employee Database Cleaner**

Goal: Clean messy HR data and make it reporting-ready.

---

# Original Dataset Issues

| Problem | Example |
|--------|---------|
| Duplicate IDs | E103 repeated |
| Inconsistent Dept | IT / it |
| Manual entry risk | Status values |
| Need better formatting | Raw sheet |
| Names combined | Rahul Sharma |

---

# 1. Convert Dataset to Table

## Steps

1. Select data:

```text
A1:F7
```

2. Press:

```text
Ctrl + T
```

3. Tick:

```text
My table has headers
```

4. Click OK

---

# Solution Benefit

- Filter arrows added  
- Auto formatting  
- Dynamic rows  
- Easier formulas

---

# 2. Remove Duplicate Emp IDs

## Steps

1. Select table  
2. Data → Remove Duplicates  
3. Select only:

```text
Emp ID
```

4. OK

---

# Duplicate Removed

Removed one repeated:

```text
E103
```

---

# Final Rows After Cleanup

| Emp ID | Full Name |
|-------|-----------|
| E101 | Rahul Sharma |
| E102 | Priya Das |
| E103 | Amit Roy |
| E104 | Neha Sen |
| E105 | Karan Paul |

---

# 3. Highlight Salary < 40000

## Steps

1. Select Salary column  
2. Home → Conditional Formatting  
3. Highlight Cells Rules → Less Than  
4. Enter:

```text
40000
```

---

# Highlighted Row

| Name | Salary |
|------|-------|
| Karan Paul | 39000 |

---

# 4. Highlight Duplicate Emp IDs

## Steps

1. Select Emp ID column  
2. Conditional Formatting  
3. Highlight Cells Rules  
4. Duplicate Values

---

# Highlighted Value

```text
E103
```

(appears twice)

---

# 5. Create Dept Dropdown

## Allowed Values

```text
IT,HR,Finance,Sales,Operations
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

# 6. Standardize Dept Names

## Problem

```text
it
```

## Formula

```excel
=UPPER(C2)
```

## Result

```text
IT
```

---

# 7. Split Full Name

## Example

```text
Rahul Sharma
```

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

# 8. Count Active Employees

## Formula

```excel
=COUNTIF(F2:F7,"Active")
```

## Answer

```text
5
```

(If duplicate row still present)

After removing duplicate:

```text
4
```

---

# 9. Find Average Salary

## Formula

```excel
=AVERAGE(E2:E7)
```

## Answer (with duplicate)

```text
44333.33
```

Approx.

---

# 10. Create Named Range

## Example

Create department list in cells:

```text
J2:J6
```

Values:

```text
IT
HR
Finance
Sales
Operations
```

Select cells → Name Box → type:

```text
DeptList
```

Then use in Data Validation:

```excel
=DeptList
```

---

# 11. Highlight Inactive Employees in Red

## Steps

1. Select full table  
2. Conditional Formatting → New Rule  
3. Use formula:

```excel
=$F2="Inactive"
```

4. Choose red fill

---

# Highlighted Row

| Name | Status |
|------|-------|
| Neha Sen | Inactive |

---

# 12. Which City Has Most Employees?

## Count by City

| City | Count |
|------|------|
| Pune | 2 |
| Kolkata | 1 |
| Mumbai | 1 |
| Delhi | 1 |
| Chennai | 1 |

## Answer

```text
Pune
```

(duplicate row included)

After duplicate removal:

All cities = 1 each

---

# Interview Explanation

> I cleaned an HR master file by removing duplicates, standardizing departments, creating validation dropdowns, using conditional formatting for anomalies, and preparing structured data for reporting.

---

# Best Analyst Learnings

- Clean data before reporting  
- Standardize text values  
- Prevent future bad entries  
- Use tables for dynamic files

---

# Next Phase

## Phase 4: Lookup Mastery

- VLOOKUP  
- HLOOKUP  
- XLOOKUP  
- INDEX + MATCH  

## Project:
Product Price Lookup System