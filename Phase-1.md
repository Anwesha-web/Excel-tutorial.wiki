# Phase 1: Excel Basics (Foundation) – Complete Tutorial

## Project: Student Marks Tracker

## Learn BOTH Methods
- Without Table formulas (normal ranges)
- With Table formulas (Excel Tables)

This helps because in jobs/interviews you may see **both styles**.

---

## What You’ll Learn

- Excel interface  
- Rows / Columns / Cells / Sheets  
- Data entry & formatting  
- Convert data to Table (`Ctrl + T`)  
- Sort & Filter  
- Freeze Panes  
- Find & Replace  
- Basic formulas:
  - `SUM`
  - `AVERAGE`
  - `COUNT`
  - `MIN`
  - `MAX`
  - `IF`

- Difference between normal formulas vs table formulas

---

## 1. Understand Excel Interface

| Item | Meaning |
|------|---------|
| Row | Horizontal line (1,2,3...) |
| Column | Vertical line (A,B,C...) |
| Cell | Box like A1 |
| Formula Bar | Shows formula |
| Sheet Tab | Bottom worksheet tabs |

---

## 2. Enter This Data

| Name | Math | Science | English |
|------|------|---------|---------|
| Rahul | 78 | 82 | 75 |
| Priya | 92 | 88 | 91 |
| Amit | 55 | 60 | 58 |
| Neha | 40 | 35 | 45 |
| Karan | 68 | 72 | 70 |

---

# PART A — Without Table (Normal Excel Method)

Uses normal cell references like A1, B2, etc.

---

## 3A. Add Total Column

In **E1** type:

```excel
Total
```

In **E2**:

```excel
=SUM(B2:D2)
```

Drag formula downward.

---

## 4A. Add Average Column

In **F1**:

```excel
Average
```

In **F2**:

```excel
=AVERAGE(B2:D2)
```

Drag downward.

---

## 5A. Add Result Column

In **G1**:

```excel
Result
```

In **G2**:

```excel
=IF(F2>=40,"Pass","Fail")
```

Drag downward.

---

## 6A. Summary Formulas (Normal Method)

### Highest Total

```excel
=MAX(E2:E6)
```

### Lowest Total

```excel
=MIN(E2:E6)
```

### Number of Students

```excel
=COUNT(E2:E6)
```

### Class Average

```excel
=AVERAGE(E2:E6)
```

---

## Benefits of Normal Method

- Easy for beginners  
- Common in old files  
- Good for small data

---

## Limitations

- Need to drag formulas manually  
- New rows may not auto include  
- Less dynamic

---

# PART B — Convert Data to Table (Best for Analysts)

---

## 3B. Convert to Table

Select full range:

```text
A1:G6
```

Press:

```text
Ctrl + T
```

Tick:

```text
My table has headers
```

Click OK.

---

## What Happens?

- Filter arrows appear in headers  
- Better formatting  
- Auto formulas  
- Auto expansion

---

## 4B. Add Total (Table Formula)

```excel
=SUM([@Math]:[@English])
```

Excel auto fills whole column.

---

## 5B. Add Average

```excel
=AVERAGE([@Math]:[@English])
```

---

## 6B. Add Result

```excel
=IF([@Average]>=40,"Pass","Fail")
```

---

## 7B. Summary Formulas (Table Method)

If table name is **Table1**

### Highest Total

```excel
=MAX(Table1[Total])
```

### Lowest Total

```excel
=MIN(Table1[Total])
```

### Number of Students

```excel
=COUNT(Table1[Total])
```

### Class Average

```excel
=AVERAGE(Table1[Total])
```

---

## Why Table Method Is Better

- Auto expands when new row added  
- Formulas auto apply  
- Cleaner formulas  
- Best for Pivot Tables  
- Best for dashboards

---

## Formula Comparison

### Normal Formula

```excel
=SUM(B2:D2)
```

### Table Formula

```excel
=SUM([@Math]:[@English])
```

Meaning:

```text
Sum current row values from Math to English
```

---

## Add New Student Test

Add below last row:

```text
Ritu | 88 | 90 | 91
```

### Normal Range

May need to drag formulas again.

### Table

Auto expands + formulas auto apply.

---

## 8. Sort Data

Use header arrows.

Example:

Sort **Total** from Largest to Smallest.

Topper comes first.

---

## 9. Filter Data

Show only:

- Pass students  
- Fail students  
- Specific names

---

## 10. Freeze Panes

Go to:

```text
View → Freeze Top Row
```

Header stays visible while scrolling.

---

## 11. Find & Replace

Shortcut:

```text
Ctrl + H
```

Example:

```text
Rahul → Rahul Sharma
```

---

## 12. Final Output

```text
---------------------------------------------------------
Name   Math Science English Total Avg Result
Rahul   78    82      75    235 78.3 Pass
Priya   92    88      91    271 90.3 Pass
Amit    55    60      58    173 57.7 Pass
Neha    40    35      45    120 40.0 Pass
Karan   68    72      70    210 70.0 Pass
---------------------------------------------------------
```

---

## 13. Practice Tasks

1. Build using normal formulas  
2. Convert same data to table  
3. Compare formulas  
4. Add 5 students and test auto expansion

---

## 14. Interview Answer

> I am comfortable using both standard Excel formulas and structured table references. I prefer Excel Tables for scalable reporting and dynamic datasets.

---

## 15. Real Data Analyst Habit

Whenever you receive raw data:

```text
Step 1 = Convert to Table
```

---

## Next Phase

### Phase 2: Essential Data Analyst Excel

- IF  
- COUNTIF  
- SUMIF  
- COUNTIFS  
- SUMIFS  
- LEFT / RIGHT / MID  
- TRIM / CONCAT  
- TODAY / MONTH / YEAR / DATEDIF  

### Project:
Employee Attendance & Salary Report