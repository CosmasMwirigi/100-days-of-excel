# Day 9: Power Query

Today I learnt Power Query, Excel's ETL tool: it Extracts data from a source, Transforms it, and Loads it where I need it. Every step is recorded, so a clean-up I build once re-runs with one click on every new file.

Download [`day09_power_query_practice.xlsx`](./day09_power_query_practice.xlsx) (12 tasks with Check cells and an Answers sheet) and [`day09_csv_folder.zip`](./day09_csv_folder.zip) (three monthly CSV files for the From Folder task).

---

## What Power Query is

![Power Query](./images/day9-01-what-is-power-query.png)

| Step | Means | Example |
|---|---|---|
| Extract | Connect and pull data in | Tables, CSV, folders, databases, web pages |
| Transform | Clean and reshape | Trim spaces, fix types, remove duplicates, add Revenue |
| Load | Send the result out | A sheet, a pivot table, or the Data Model |

**Where:** Data > Get & Transform Data. The same engine runs in Power BI, Dataverse and Azure Data Lake Storage dataflows.

## Why Power Query

![Why Power Query](./images/day9-02-why-power-query.png)

- **Automation:** build the steps once; next week, Data > Refresh All.
- **Reproducibility:** the same steps give the same result on every file.
- **Beyond 1 million rows:** a sheet stops at 1,048,576 rows; loading to the Data Model holds tens of millions.

## The Power Query Editor

![The Editor](./images/day9-03-editor.png)

| Part | What it does |
|---|---|
| Queries pane | Every query in the workbook |
| Preview | The data after the selected step |
| Applied Steps | Every change, in order; click one to go back in time |
| Formula bar | The M code of the step |
| Home / Transform / Add Column / View | Load and combine / change a column / add a column / data profiling |

If a source file moves: **Data Source Settings > Change Source**.

## EDA in the Editor

![EDA](./images/day9-04-eda.png)

EDA (exploratory data analysis) means inspecting a dataset to find patterns, anomalies and quality problems before analysing it. **View > Column quality, Column distribution, Column profile.**

On 20 messy practice orders: Units shows **85% valid, 5% error, 10% empty**; City shows **7 distinct** values where there should be 5, until Trim and Capitalize Each Word fix it; OrderID shows a duplicate order.

## Transformations

![Transformations](./images/day9-05-transformations.png)

| Transformation | Example |
|---|---|
| Change Type | Text "1200" becomes the number 1200 |
| Trim / Capitalize Each Word | " amina WANJIRU " becomes "Amina Wanjiru" |
| Split Column | "Kenya - Nairobi" into Country and City |
| Group By | Revenue per Category inside the query |
| Conditional Column | If Units >= 10 then "Bulk" else "Single" |
| Unpivot Other Columns | A 4 x 6 report grid becomes 24 rows of Region, Month, Sales |

## Append vs Merge

![Append vs Merge](./images/day9-06-append-merge.png)

| | Append | Merge |
|---|---|---|
| Adds | Rows | Columns |
| Needs | Same column names | A shared key |
| Practice | Jan + Feb + Mar = 30 rows | Sales + Products on ProductID |

| Join kind | Keeps | Practice result |
|---|---|---|
| Left Outer | All sales, matched products | 30 rows |
| Inner | Matches only | 28 rows, revenue 84,750 |
| Left Anti | Sales with no product | 2 orphan orders |
| Right Anti | Products with no sales | 1 (Mouse) |

## Folders, the web and big data

![Folder, Web, Big Data](./images/day9-07-folder-web-big.png)

- **From Folder:** Data > Get Data > From File > From Folder > Combine. Three CSVs become 30 rows; next month just drop in the new file and refresh.
- **From Web:** Data > From Web > paste a URL > pick a table in the Navigator.
- **More than 1M rows:** Close & Load To > Only Create Connection + Add this data to the Data Model, then a PivotTable from the Data Model.

## The M language

![M language](./images/day9-08-m-language.png)

```
let
    Source = Excel.CurrentWorkbook(){[Name="Sales"]}[Content],
    Added = Table.AddColumn(Source, "Revenue", each [Units] * [Price])
in
    Added
```

Every click writes a line of M (Home > Advanced Editor). M is case-sensitive.

## Files

| File | What's in it |
|---|---|
| [`day09_power_query_practice.xlsx`](./day09_power_query_practice.xlsx) | Sales by month, Products, a wide report and messy orders, with 12 checked tasks |
| [`day09_csv_folder.zip`](./day09_csv_folder.zip) | Three monthly CSV files for From Folder |

## Key takeaways

- Power Query is ETL: build the clean-up once, refresh forever.
- Use the View tab's column quality, distribution and profile for EDA before you analyse.
- Append adds rows; Merge adds columns. Left Anti finds records with no match.
- Unpivot Other Columns turns report-shaped data into analysis-ready rows.
- More than a million rows? Load to the Data Model, not a sheet.

Watch short Excel lessons built from these notes on YouTube: [Taught By A Stranger](https://www.youtube.com/@TaughtByAStranger).

---

[Back to all days](../README.md)
