# Phase 2: Essential Data Analyst Excel

## Project: Employee Attendance & Salary Report

This phase teaches the **most used business formulas** for Data Analysts.

You’ll learn how companies track:

- Attendance
- Salary
- Bonus
- Overtime
- Employee tenure
- Text cleaning
- Date calculations

---

# What You’ll Learn

## Logical Formulas
- `IF`

## Conditional Counting / Summing
- `COUNTIF`
- `SUMIF`
- `COUNTIFS`
- `SUMIFS`

## Text Functions
- `LEFT`
- `RIGHT`
- `MID`
- `TRIM`
- `CONCAT`

## Date Functions
- `TODAY`
- `MONTH`
- `YEAR`
- `DATEDIF`

---

# Project Dataset

| Emp ID | Name | Dept | Join Date | Present Days | Basic Salary | Overtime Hours |
|-------|------|------|----------|-------------|-------------|---------------|
| E101 | Rahul | IT | 10-Jan-2022 | 26 | 40000 | 10 |
| E102 | Priya | HR | 15-Mar-2021 | 24 | 38000 | 5 |
| E103 | Amit | IT | 01-Jun-2020 | 20 | 42000 | 15 |
| E104 | Neha | Finance | 11-Aug-2023 | 27 | 39000 | 2 |
| E105 | Karan | IT | 05-Dec-2019 | 18 | 45000 | 20 |

---

# Recommended First Step

Convert dataset into a Table:

```text
Ctrl + T
```

---

# 1. IF Function

## Syntax

```excel
=IF(logical_test, value_if_true, value_if_false)
```

## Meaning of Parameters

| Parameter | Meaning |
|----------|---------|
| `logical_test` | Condition to check |
| `value_if_true` | Return if condition is true |
| `value_if_false` | Return if condition is false |

## Example

```excel
=IF(E2>=22,"Good","Low")
```

## Explanation

| Part | Meaning |
|------|---------|
| `E2>=22` | Is Present Days 22 or more? |
| `"Good"` | If yes |
| `"Low"` | If no |

## Table Version

```excel
=IF([@[Present Days]]>=22,"Good","Low")
```

---

# 2. COUNTIF Function

## Syntax

```excel
=COUNTIF(range, criteria)
```

## Parameters

| Parameter | Meaning |
|----------|---------|
| `range` | Cells to check |
| `criteria` | What to count |

## Example

```excel
=COUNTIF(C2:C6,"IT")
```

## Explanation

Count how many cells in Dept column contain **IT**.

---

# 3. SUMIF Function

## Syntax

```excel
=SUMIF(range, criteria, sum_range)
```

## Parameters

| Parameter | Meaning |
|----------|---------|
| `range` | Where condition is checked |
| `criteria` | Condition |
| `sum_range` | Values to total |

## Example

```excel
=SUMIF(C2:C6,"IT",F2:F6)
```

## Explanation

If Dept = IT, add corresponding salaries.

---

# 4. COUNTIFS Function

## Syntax

```excel
=COUNTIFS(criteria_range1, criteria1, criteria_range2, criteria2)
```

## Parameters

| Parameter | Meaning |
|----------|---------|
| `criteria_range1` | First column to check |
| `criteria1` | First condition |
| `criteria_range2` | Second column to check |
| `criteria2` | Second condition |

## Example

```excel
=COUNTIFS(C2:C6,"IT",E2:E6,">=22")
```

## Explanation

Count employees where:

- Dept = IT  
- Present Days >= 22

---

# 5. SUMIFS Function

## Syntax

```excel
=SUMIFS(sum_range, criteria_range1, criteria1, criteria_range2, criteria2)
```

## Parameters

| Parameter | Meaning |
|----------|---------|
| `sum_range` | Values to add |
| `criteria_range1` | First condition column |
| `criteria1` | First condition |
| `criteria_range2` | Second condition column |
| `criteria2` | Second condition |

## Example

```excel
=SUMIFS(F2:F6,C2:C6,"IT",E2:E6,">=22")
```

## Explanation

Add salaries where:

- Dept = IT  
- Present Days >= 22

---

# 6. LEFT Function

## Syntax

```excel
=LEFT(text, num_chars)
```

| Parameter | Meaning |
|----------|---------|
| `text` | Source text |
| `num_chars` | Characters from left |

## Example

```excel
=LEFT(B2,1)
```

Returns first letter:

```text
R
```

---

# 7. RIGHT Function

## Syntax

```excel
=RIGHT(text, num_chars)
```

## Example

```excel
=RIGHT(A2,2)
```

Returns:

```text
01
```

---

# 8. MID Function

## Syntax

```excel
=MID(text, start_num, num_chars)
```

| Parameter | Meaning |
|----------|---------|
| `text` | Source text |
| `start_num` | Starting position |
| `num_chars` | Number of characters |

## Example

```excel
=MID(B2,2,3)
```

Rahul → `ahu`

---

# 9. TRIM Function

## Syntax

```excel
=TRIM(text)
```

Removes extra spaces.

Example:

```text
"  Rahul  " → "Rahul"
```

---

# 10. CONCAT Function

## Syntax

```excel
=CONCAT(text1,text2,...)
```

## Example

```excel
=CONCAT(B2," - ",C2)
```

Result:

```text
Rahul - IT
```

---

# 11. TODAY Function

## Syntax

```excel
=TODAY()
```

Returns today's date.

---

# 12. MONTH Function

## Syntax

```excel
=MONTH(serial_number)
```

Example:

```excel
=MONTH(D2)
```

Returns join month number.

---

# 13. YEAR Function

## Syntax

```excel
=YEAR(serial_number)
```

Example:

```excel
=YEAR(D2)
```

Returns join year.

---

# 14. DATEDIF Function

## Syntax

```excel
=DATEDIF(start_date, end_date, unit)
```

| Parameter | Meaning |
|----------|---------|
| `start_date` | From date |
| `end_date` | To date |
| `unit` | `"Y"` years, `"M"` months, `"D"` days |

## Example

```excel
=DATEDIF(D2,TODAY(),"Y")
```

Years of service.

---

# Salary Calculation Project

## Overtime Pay

```excel
=[@[Overtime Hours]]*500
```

## Gross Salary

```excel
=[@[Basic Salary]]+[@[Overtime Pay]]
```

## Bonus

```excel
=IF([@[Present Days]]>=25,3000,1000)
```

## Final Salary

```excel
=[@[Gross Salary]]+[@Bonus]
```

---

# Practice Tasks

1. Count Finance employees  
2. Total salary of HR  
3. Employees joined before 2022  
4. Create Name + Dept column  
5. Highest overtime employee

---

# Real Company Use Cases

- Payroll reports  
- Attendance dashboards  
- Headcount analysis  
- Tenure analysis  
- Department cost reports

---

# Next Phase

## Phase 3: Intermediate Excel (Must Know)

- Tables  
- Conditional Formatting  
- Data Validation  
- Remove Duplicates  
- Text to Columns  
- Named Ranges  

## Project:
HR Employee Database Cleaner