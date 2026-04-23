# Phase 4: Lookup Mastery

## Project: Product Price Lookup System

This phase teaches one of the most important real-job Excel skills:

```text
How to fetch data from another table automatically
```

Used in:

- Product pricing  
- Employee master lookup  
- Customer mapping  
- SKU reports  
- Department mapping  
- Dashboard automation

---

# What You’ll Learn

## Lookup Functions

- `VLOOKUP`
- `HLOOKUP`
- `XLOOKUP`
- `INDEX + MATCH`

---

# Real Business Scenario

Sales team enters Product Code.

Excel should automatically return:

- Product Name  
- Category  
- Price  
- Stock Status

---

# Master Table (Source Data)

| Product Code | Product Name | Category | Price | Stock |
|-------------|-------------|----------|------|------|
| P101 | Laptop | Electronics | 55000 | Yes |
| P102 | Phone | Electronics | 30000 | Yes |
| P103 | Chair | Furniture | 5000 | No |
| P104 | Table | Furniture | 9000 | Yes |
| P105 | Monitor | Electronics | 12000 | Yes |

Range:

```text
A2:E6
```

---

# Entry Table (User Input)

| Product Code | Product Name | Price |
|-------------|-------------|------|
| P102 | ? | ? |
| P104 | ? | ? |
| P105 | ? | ? |

---

# 1. VLOOKUP

## Syntax

```excel
=VLOOKUP(lookup_value, table_array, col_index_num, range_lookup)
```

## Example

Return Product Name:

```excel
=VLOOKUP(G2,$A$2:$E$6,2,FALSE)
```

## Meaning

| Part | Meaning |
|------|---------|
| `G2` | Product Code entered |
| `$A$2:$E$6` | Master table |
| `2` | Return 2nd column |
| `FALSE` | Exact match |

---

# Return Price

```excel
=VLOOKUP(G2,$A$2:$E$6,4,FALSE)
```

---

# Limitation of VLOOKUP

- Lookup column must be leftmost  
- Hardcoded column number  
- Breaks if columns inserted

---

# 2. HLOOKUP

Used horizontally.

## Example

```excel
=HLOOKUP("Price",A1:E2,2,FALSE)
```

Less common in jobs.

---

# 3. XLOOKUP (Modern Best)

## Syntax

```excel
=XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found])
```

## Product Name

```excel
=XLOOKUP(G2,A2:A6,B2:B6,"Not Found")
```

## Price

```excel
=XLOOKUP(G2,A2:A6,D2:D6,"Not Found")
```

---

# Why XLOOKUP Better

- Lookup left or right  
- Cleaner formula  
- Built-in not found message  
- Replaces VLOOKUP

---

# 4. INDEX + MATCH

## Syntax

```excel
=INDEX(return_range, MATCH(value, lookup_range,0))
```

## Example Price

```excel
=INDEX(D2:D6, MATCH(G2,A2:A6,0))
```

---

# Meaning

## MATCH

Find row position of Product Code.

## INDEX

Return value from Price column.

---

# Why Important?

Used in older companies and interviews.

---

# Final Output Example

| Product Code | Product Name | Price |
|-------------|-------------|------|
| P102 | Phone | 30000 |
| P104 | Table | 9000 |
| P105 | Monitor | 12000 |

---

# Nice Practice Questions

## Beginner

1. Return Product Name using VLOOKUP  
2. Return Price using VLOOKUP  
3. Return Stock using XLOOKUP

## Intermediate

4. Show "Invalid Code" if not found  
5. Return Category using INDEX+MATCH  
6. Find price of P103

## Analyst Style

7. Lookup Employee Dept by Emp ID  
8. Lookup City from customer table  
9. Build invoice auto-fill using Product Code  
10. Compare VLOOKUP vs XLOOKUP

---

# Common Errors

## #N/A

Code not found.

Use:

```excel
=IFERROR(VLOOKUP(...),"Not Found")
```

---

# Absolute Reference Important

Use:

```excel
$A$2:$E$6
```

So range doesn’t move while dragging.

---

# Interview Questions

## Why XLOOKUP over VLOOKUP?

Flexible and easier.

## Why INDEX+MATCH?

Dynamic and robust.

## Why FALSE in VLOOKUP?

Exact match.

---

# Real Company Use Cases

- Product pricing sheets  
- Employee mapping  
- Cost center mapping  
- Region mapping  
- Dashboard backend formulas

---

# Next Phase

## Phase 5: Pivot Tables & Reports

- Pivot Tables  
- Pivot Charts  
- Group by month/year  
- Top N analysis  
- Slicers  

## Project:
Sales Summary MIS Report