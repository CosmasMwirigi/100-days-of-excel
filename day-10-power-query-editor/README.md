# Day 10: Power Query Editor Deep Dive

Day 9 was what Power Query is. Day 10 was working inside the Editor: shaping columns, combining tables with all six join kinds, fuzzy matching, and reading and writing the M code behind every click.

Download [`day10_power_query_editor_practice.xlsx`](./day10_power_query_editor_practice.xlsx): six Excel tables, 23 challenges with Check cells, 5 bonus experiments, an Examples sheet with the M code, and an Answers sheet.

---

## Opening the Editor

![Opening the Editor](./images/day10-01-power-query-editor.png)

| Way in | How |
|---|---|
| Get Data | Data > Get Data > pick a source > **Transform Data** (not Load) |
| From Table/Range | Click inside a table > Data > From Table/Range |
| Alt + F12 | Opens the Editor straight away (Microsoft 365, Windows) |

**Transform** tab changes a column in place. **Add Column** keeps the original and adds a new one.

## Index column, Duplicate and Reference

![Index, Duplicate, Reference](./images/day10-02-index-duplicate-reference.png)

- **Index Column:** Add Column > Index Column > From 0, From 1 or Custom. 24 orders indexed From 1 end at 24.
- **Duplicate:** an independent copy of every step.
- **Reference:** a new query that starts from the original's result (`Source = Orders`). Change the original and every reference follows.

## Split and Unpivot

![Split and Unpivot](./images/day10-03-split-unpivot.png)

| Transformation | Example | Result |
|---|---|---|
| Split by delimiter (space-dash-space) | "Kenya - Nairobi" | Kenya, Nairobi |
| Extract > Text Before Delimiter ("-") | "NRB-2026-0001" | NRB |
| Unpivot Other Columns | 4 regions x 4 quarters | 16 rows |

## Group By and Conditional Column

![Group By and Conditional Column](./images/day10-04-group-by-conditional.png)

- **Group By (Advanced):** City, Orders = Count Rows, Units = Sum of Units. Kisumu leads with 43 units.
- **Conditional Column:** if Units >= 10 then "Bulk" else "Single": 4 Bulk orders.

## Column From Examples and Custom Column

![Column From Examples](./images/day10-05-examples-custom-column.png)

Type "Amina Wanjiru" next to "WANJIRU, Amina" and Power Query writes the M. For logic the form can't do, use a Custom Column:

```
if [Revenue] >= 50000 then "High"
else if [Revenue] >= 10000 then "Medium"
else "Low"
```

## Append, Merge and the six join kinds

![Joins](./images/day10-06-joins.png)

Orders (24 rows, 2 with an unknown product P07) merged with Products (6 rows, Mouse never ordered):

| Join kind | Keeps | Rows |
|---|---|---|
| Left Outer | All orders, matched products | 24 |
| Right Outer | All products, matched orders | 23 |
| Full Outer | Everything from both | 25 |
| Inner | Only matches | 22 |
| Left Anti | Orders with no product | 2 |
| Right Anti | Products never ordered | 1 (Mouse) |

Append: Orders (24) + Orders_Late (6) = 30 rows.

## Fuzzy matching

![Fuzzy Matching](./images/day10-07-fuzzy-matching.png)

A normal merge is case-sensitive: only 20 of 24 typed names matched the customer list. Tick **Use fuzzy matching** and set the similarity threshold (default 0.80), Ignore case, Match by combining text parts, Maximum number of matches, or a Transformation table of aliases.

## The M language

![M language](./images/day10-08-m-language.png)

```
let
    Source = Orders,
    Bulk = Table.SelectRows(Source, each [Units] >= 10)
in
    Bulk
```

`[Units]` is a value in the current row, `{"Units"}` is a list of column names, and `#"Changed Type"` is a step name with spaces. The Advanced Editor checks the syntax: "No syntax errors have been detected".

## Steps and custom functions

![Steps and Custom Functions](./images/day10-09-steps-functions.png)

- **Extract Previous** (right-click a step) moves the earlier steps into a new query.
- **Custom function:** `(price as number) as number => price * 1.16`, named `fnAddVAT`. `fnAddVAT(85000)` returns 98,600.
- **Invoke Custom Function** (Add Column tab) runs it on every row.

## Files

| File | What's in it |
|---|---|
| [`day10_power_query_editor_practice.xlsx`](./day10_power_query_editor_practice.xlsx) | Orders, Orders_Late, Products, Customers, Targets and Staff tables, with 23 checked tasks |

## Key takeaways

- Reference a clean base query instead of duplicating it.
- Unpivot Other Columns turns report-shaped data into analysis-ready rows.
- Learn all six join kinds: the Anti joins find what's missing.
- Use fuzzy matching for hand-typed names, and check for wrong matches.
- Every click is M. Read it in the Advanced Editor and write your own functions.

Watch short Excel lessons built from these notes on YouTube: [Taught By A Stranger](https://www.youtube.com/@TaughtByAStranger).

---

[Back to all days](../README.md)
