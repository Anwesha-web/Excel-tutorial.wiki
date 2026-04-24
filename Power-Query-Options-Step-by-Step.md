# Power Query Menu Options Explained Step by Step

These are common **Power Query** data-cleaning actions used in Advanced Excel.

Open Power Query first:

```text
Data → Get Data → From Table/Range
```

(or import CSV/Workbook)

Then Power Query Editor opens.

---

# 1. Remove Rows

## Why Use It

Delete unwanted rows such as:

- Blank rows  
- Top titles  
- Summary rows  
- Errors  
- Duplicate headers

---

## Example Raw Data

| Name | Sales |
|------|------|
| Report Generated on 1-Apr | |
| Rahul | 5000 |
| Priya | 7000 |

Need first row removed.

---

## Step-by-Step

### Remove Top Rows

1. In Power Query Editor  
2. Go to:

```text
Home → Remove Rows → Remove Top Rows
```

3. Enter:

```text
1
```

4. OK

First row removed.

---

### Remove Blank Rows

1. Select table  
2. Go to:

```text
Home → Remove Rows → Remove Blank Rows
```

---

### Remove Errors

```text
Home → Remove Rows → Remove Errors
```

---

# 2. Remove Duplicates

## Why Use It

If same customer/product repeated accidentally.

---

## Example

| Product |
|--------|
| Laptop |
| Phone |
| Laptop |

Need only unique rows.

---

## Step-by-Step

1. Select column(s)

Example:

```text
Product
```

2. Go to:

```text
Home → Remove Rows → Remove Duplicates
```

or right-click column:

```text
Remove Duplicates
```

---

## Result

| Product |
|--------|
| Laptop |
| Phone |

---

## Important

If you select multiple columns, duplicates are checked across all selected columns.

---

# 3. Split Column

## Why Use It

Separate combined text.

Example:

```text
Rahul Sharma
```

Need:

- First Name  
- Last Name

---

## Step-by-Step

1. Select column:

```text
Full Name
```

2. Go to:

```text
Transform → Split Column
```

3. Choose:

```text
By Delimiter
```

4. Select delimiter:

```text
Space
```

5. Choose:

```text
At left-most delimiter
```

or each occurrence.

6. OK

---

## Result

| Full Name.1 | Full Name.2 |
|------------|------------|
| Rahul | Sharma |

---

## Other Split Uses

- Email by `@`
- Date by `/`
- Product code by `-`

---

# 4. Change Data Type

## Why Use It

Fix wrong formats.

Examples:

- Date stored as text  
- Sales stored as text  
- Qty decimal instead of whole number

---

## Step-by-Step

1. Select column:

```text
Date
```

2. Go to top-left datatype icon or ribbon:

```text
Transform → Data Type
```

3. Choose:

- Date  
- Whole Number  
- Decimal Number  
- Text  
- Currency

4. Confirm replace current step if asked.

---

## Example

Before:

```text
01/04/2026
```

(text)

After set to:

```text
Date
```

Now usable for month grouping.

---

# Full Real Workflow Example

Raw CSV has:

- Top title row  
- Duplicate customers  
- Full names combined  
- Sales as text

## In Power Query

1. Remove Top Rows = 1  
2. Remove Duplicates  
3. Split Full Name by Space  
4. Change Sales to Whole Number  
5. Close & Load

Done.

---

# Why Better Than Manual Excel

```text
One-time setup → future refresh reusable
```

Next month new file:

```text
Refresh
```

Same cleaning repeats automatically.

---

# Interview Answer

> I use Power Query to remove unwanted rows, eliminate duplicates, split combined columns, and correct data types for automated monthly reporting.

---

# Best Practice for You

Try in your file:

- Duplicate one product row  
- Combine names in a column  
- Import into Power Query  
- Clean using these steps