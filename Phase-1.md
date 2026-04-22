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
My