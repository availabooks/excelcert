::: {.learning}
Learning Objectives

::: {.objectives}
1. Apply table styles and style options, insert and configure a total row, resize a table, and convert a table to a range.
2. Add and remove table rows and columns, filter records, and sort by multiple columns.
3. Write and read structured references in formulas.
4. Count empty cells with COUNTBLANK and join text with TEXTJOIN.
5. Sort data with SORT and get unique values with UNIQUE.
:::
:::

Lesson 7 of *Introduction to Excel* showed you how to turn a range into a table and why tables make data easier to work with. MO-210 tests the details: every table style option, the total row's functions, resizing and converting tables, multi-level sorts, and the **structured references** that formulas use to refer to tables. It also tests two functions that round out ones you already know, COUNTBLANK and TEXTJOIN, and two dynamic array functions, SORT and UNIQUE, that sort and summarize data with a formula. This chapter covers all of them.

## Table options

Click any cell in a table to see the **Table Design** tab. It holds nearly every table setting.

### Table styles and style options

The **Table Styles** gallery has Light, Medium and Dark styles. Point at one to preview it, and click to apply it. **Clear** at the bottom of the gallery removes the style but leaves the table.

The **Table Style Options** group turns parts of the style on and off:

| Option | What it does |
|---|---|
| **Header Row** | Shows or hides the row of column headings. |
| **Total Row** | Adds a row at the bottom for totals (see below). |
| **Banded Rows** | Shades every other row. |
| **Banded Columns** | Shades every other column. |
| **First Column** | Formats the first column in bold, like a heading. |
| **Last Column** | Formats the last column in bold, for row totals. |
| **Filter Button** | Shows or hides the arrows in the header row. |

::: {.tip}
Tasks describe style options by their look. "Shade alternate columns" means **Banded Columns**. "Emphasize the values in the first column" means **First Column**. "Remove the arrows from the column headings" means turning off **Filter Button**.
:::

### The table name

Every table has a name, such as *Table1*. The name appears in structured references and in the Name Box list. To change it, type a new name in the **Table Name** box at the left of the Table Design tab and press **Enter**. Table names follow the same rules as range names: no spaces, and they must start with a letter or an underscore.

### The total row

Check **Total Row** (or press **Ctrl+Shift+T**) to add a row labeled *Total* below the table. Excel usually totals the last column. Click any cell in the total row to see an arrow, and choose a calculation from its list: **None**, **Average**, **Count**, **Count Numbers**, **Max**, **Min**, **Sum**, **StdDev**, **Var** or **More Functions**.

The total row uses the SUBTOTAL function, such as `=SUBTOTAL(109,[Amount])`. SUBTOTAL ignores rows hidden by a filter, so the totals always describe the visible data. To put a label in the total row, such as *Average Price*, type it in the cell.

### Adding and removing rows and columns

A table grows on its own:

- **Type in the row just below the table**, and the table expands to include it.
- **Type in the column just to the right**, and the table adds a column.
- **Press Tab in the last cell** of the table to add a new row.

You can also right-click a cell in the table and choose **Insert › Table Rows Above** or **Table Columns to the Left**, or **Delete › Table Rows** or **Table Columns**. These change only the table, not the whole worksheet row or column.

### Resizing a table

To change a table's range directly, choose **Table Design › Resize Table** and type or select the new range. It must keep the same header row. You can also drag the small resize handle at the table's lower-right corner.

### Converting a table to a range

**Table Design › Convert to Range** turns the table back into ordinary cells. Excel asks you to confirm. Afterward:

- the formatting stays, but banding no longer updates when you sort or insert rows
- the filter buttons disappear
- structured references in formulas become ordinary cell references

::: {.caution}
Converting to a range can't be undone with the table settings. You'd have to create the table again. Read the task carefully. "Remove the table formatting" means **Clear** in the Table Styles gallery, not Convert to Range.
:::

## Filtering and multi-level sorting

### Filtering records

The arrow in each column heading opens the filter menu. Uncheck values to hide those rows, or use the menu's special filters:

- **Text Filters**: Equals, Does Not Equal, Begins With, Ends With, Contains, Does Not Contain and Custom Filter.
- **Number Filters**: Equals, Greater Than, Less Than, Between, **Top 10** (which can show the top or bottom *n* items or percent), Above Average and Below Average.
- **Date Filters**: Tomorrow, Today, This Week, Last Month, Next Quarter, Year to Date, Between and many more.
- **Filter by Color**: shows only rows with a particular cell color or font color.

Filters on several columns combine. Only rows that pass *every* column's filter stay visible. The **Custom Filter** dialog box can combine two conditions on one column with **And** or **Or**, such as *Amount is greater than 500 And less than 1,000*.

To remove a column's filter, choose **Clear Filter From "Column"** in its menu. To remove every filter, choose **Data › Clear**. A filtered column shows a funnel icon on its arrow, and the status bar shows how many records are visible, such as *14 of 120 records found*.

### Sorting by multiple columns

A one-column sort uses **A to Z** or **Z to A** in the filter menu. To sort by more than one column, such as by region and then by sales within each region, use the **Sort** dialog box (**Data › Sort**):

1. Click any cell in the table or range and choose **Data › Sort**.
2. Check that **My data has headers** is selected. It is automatically for a table.
3. In the first level, choose the **Sort by** column, what to **Sort On** (usually *Cell Values*) and the **Order**.
4. Click **Add Level** and choose the **Then by** column, sort-on setting and order.
5. Add more levels as needed, and click **OK**.

Excel sorts by the first level, then breaks ties with the second, and so on. Use **Move Up** and **Move Down** to change the order of levels, **Delete Level** to remove one, and **Copy Level** to duplicate one.

Other choices in the Sort dialog box:

- **Sort On** can be *Cell Values*, *Cell Color*, *Font Color* or *Conditional Formatting Icon*. For colors, choose the color and whether it goes **On Top** or **On Bottom**.
- **Order** can be *A to Z*, *Z to A*, *Smallest to Largest*, *Largest to Smallest* or **Custom List**, for orders like *Low, Medium, High* or month names.
- **Options** sets case-sensitive sorting, or sorts left to right (by rows instead of columns).

::: {.tip}
Tasks give sort levels in plain words: "Sort the table by *Region* in alphabetical order, then by *Sales* from highest to lowest." That's two levels. The first is Region, A to Z. The second is Sales, Largest to Smallest. Make sure the levels are in the order the task gives.
:::

## Structured references

When a formula refers to a table, Excel uses **structured references**, which name the table and column instead of using cell addresses. You don't have to type them. Click table cells while you build a formula and Excel writes them for you. You do need to read them, and the exam expects you to use them.

### The parts of a structured reference

Suppose a table named *Orders* has the columns *Item*, *Qty* and *Unit Price*.

| Reference | Refers to |
|---|---|
| `Orders[Qty]` | All the data in the *Qty* column, without the heading or total |
| `[@Qty]` | The *Qty* value **in the same row** as the formula |
| `[@[Unit Price]]` | The same, for a column name with a space (extra brackets) |
| `Orders[#Headers]` | The header row |
| `Orders[#Totals]` | The total row |
| `Orders[#Data]` | All data rows |
| `Orders[#All]` | The whole table, including headers and totals |
| `Orders[[#Totals],[Qty]]` | The total row's cell in the *Qty* column |
| `Orders[[Qty]:[Unit Price]]` | The data in every column from *Qty* to *Unit Price* |

### Calculated columns

Type a formula in an empty column of a table and press **Enter**, and Excel fills it down the whole column automatically. This is a **calculated column**. For example, in a new *Total* column, the formula `=[@Qty]*[@[Unit Price]]` multiplies each row's quantity by its unit price. New rows added to the table get the formula automatically.

If you want only one cell to have the formula, click the **AutoCorrect Options** button that appears and choose **Undo Calculated Column**.

### Referring to a table from outside it

A formula outside the table uses the table's name. These formulas keep working as the table grows, because the table reference grows with it:

```text
=SUM(Orders[Qty])
=AVERAGE(Orders[Unit Price])
=COUNTIFS(Orders[Item], "Lantern")
```

::: {.tip}
"Use structured references" or "refer to the table and column by name" in a task means the formula must use a reference like `Orders[Qty]`, not `C2:C40`. If you click the table's cells while building the formula, Excel writes the structured reference for you. If you type `C2:C40`, the formula gives the same answer but won't get credit.
:::

## COUNTBLANK and TEXTJOIN

MO-210 lists two more functions that *Introduction to Excel* didn't teach. Each one finishes a family you already know.

### COUNTBLANK

Lesson 2 taught **COUNT**, which counts cells that hold numbers, and **COUNTA**, which counts cells that aren't empty. **COUNTBLANK** counts the cells that *are* empty:

```text
=COUNTBLANK(F4:F17)
=COUNTBLANK(Orders[Ship Date])
```

| The cell holds | COUNT | COUNTA | COUNTBLANK |
|---|---|---|---|
| A number, including 0 | counted | counted | not counted |
| Text | not counted | counted | not counted |
| Nothing | not counted | not counted | counted |
| A formula that returns empty text (`""`) | not counted | counted | counted |

For any range, COUNTA plus COUNTBLANK equals the number of cells, except for cells with formulas that return `""`, which both functions count.

::: {.tip}
"Count the orders that have not shipped" with an empty *Ship Date* column for unshipped orders is a COUNTBLANK task. A zero isn't blank, so COUNTBLANK won't count a cell that shows 0.
:::

### TEXTJOIN

Lesson 5 taught **CONCAT**, which joins text: `=CONCAT(B2," ",C2)`. When you join many values with the same separator between them, **TEXTJOIN** is shorter:

```text
TEXTJOIN(delimiter, ignore_empty, text1, [text2], …)
```

| Argument | Meaning |
|---|---|
| *delimiter* | The text to put between the values, such as `", "` or `" "`. |
| *ignore_empty* | **TRUE** skips empty cells, so you don't get two separators in a row. **FALSE** includes them. |
| *text1*, … | The values to join: cells, ranges or text. |

```text
=TEXTJOIN(" ", TRUE, B2, C2, D2)           first, middle and last name, skipping a blank middle name
=TEXTJOIN(", ", TRUE, Staff[Name])         every name in the column, separated by commas
=TEXTJOIN("-", FALSE, "SKU", A2, B2)       SKU-104-Blue, when A2 is 104 and B2 is Blue
```

Unlike CONCAT, TEXTJOIN puts the delimiter in for you and can take a whole range, so `=TEXTJOIN(", ", TRUE, A2:A10)` joins nine cells with one argument.

::: {.tip}
"Combine the city, state and ZIP code, separated by commas, and don't leave extra commas when a value is missing" describes TEXTJOIN with *ignore_empty* set to TRUE.
:::

## SORT and UNIQUE

SORT and UNIQUE are **dynamic array** functions, like SEQUENCE in chapter 4. Each one returns a whole list of results that spills into the cells below and beside the formula. The source data doesn't change. The formula shows a sorted or de-duplicated copy that updates whenever the source changes.

### SORT

`SORT(array, [sort_index], [sort_order], [by_col])`

| Argument | Meaning |
|---|---|
| *array* | The range or table to sort. |
| *sort_index* | Which column to sort by: 1 for the first column of *array*, 2 for the second, and so on. The default is 1. |
| *sort_order* | **1** for ascending (the default) or **-1** for descending. |
| *by_col* | **FALSE** (the default) sorts rows. **TRUE** sorts columns. You'll rarely need it. |

Examples, for a table *Staff* with the columns *Name*, *Department* and *Salary*:

```text
=SORT(Staff[Name])                    names A to Z
=SORT(Staff, 3, -1)                   the whole table, highest salary first
=SORT(Staff[[Name]:[Department]], 2)  names and departments, sorted by department
```

### UNIQUE

`UNIQUE(array, [by_col], [exactly_once])`

UNIQUE returns each different value once. Its third argument changes what "unique" means:

- **FALSE** (the default) returns every distinct value once. For a list of departments, it returns each department one time.
- **TRUE** returns only values that appear *exactly once* in the list.

```text
=UNIQUE(Staff[Department])           each department once
=UNIQUE(Staff[Department],,TRUE)     departments with only one staff member
```

### Combining them

Functions can be nested, so `=SORT(UNIQUE(Staff[Department]))` returns each department once, in alphabetical order. This is a common way to build a list for a report or a drop-down.

### Spill ranges

To refer to everything a dynamic array formula returns, add **#** after the cell that holds the formula. If `=SORT(UNIQUE(Staff[Department]))` is in cell F2, then `=COUNTA(F2#)` counts how many departments it returned, even if the number changes later.

If anything blocks the cells a formula needs, it returns `#SPILL!`. Click the warning icon to see which cells are in the way, and clear them.

::: {.note}
Dynamic array functions can't spill inside an Excel table. Put SORT, UNIQUE and SEQUENCE formulas in ordinary cells outside the table.
:::

## Practice

::: {.simmy-placeholder #ch05-practice covers="MO-210 Manage tables and table data: Create and format tables; Modify tables; Filter and sort table data. Perform operations by using formulas and functions: Use structured references in formulas; Count cells by using functions (COUNTBLANK); Format and modify text by using functions (TEXTJOIN); SORT(); UNIQUE()"}
**Simmy assessment goes here.** Exam-style tasks on table style options, the total row, resizing and converting tables, filtering, multi-level sorting, structured references, COUNTBLANK, TEXTJOIN, SORT and UNIQUE. When a student misses a task, Simmy builds the AI prompt (the task as worded, what the student did, and the correct result).

**Starting data.** A workbook named *Lakeshore Bike Rentals* with two sheets.

*Rentals*: a table named *Table1* in A1:F21 (row 1 headings, 20 data rows), style Medium 2.

| RentalID | Date | Location | Bike Type | Hours | Rate |
|---|---|---|---|---|---|
| R-1001 | 6/2/2027 | Pier | Cruiser | 3 | 12 |
| R-1002 | 6/2/2027 | Park | Mountain | 5 | 15 |
| R-1003 | 6/3/2027 | Pier | E-bike | 2 | 22 |
| R-1004 | 6/3/2027 | Station | Cruiser | 4 | 12 |
| R-1005 | 6/4/2027 | Park | Tandem | 2 | 18 |
| R-1006 | 6/4/2027 | Pier | Mountain | 6 | 15 |
| R-1007 | 6/5/2027 | Station | E-bike | 3 | 22 |
| R-1008 | 6/5/2027 | Park | Cruiser | 1 | 12 |
| R-1009 | 6/6/2027 | Pier | Cruiser | 4 | 12 |
| R-1010 | 6/6/2027 | Station | Mountain | 2 | 15 |
| R-1011 | 6/7/2027 | Park | E-bike | 5 | 22 |
| R-1012 | 6/7/2027 | Pier | Tandem | 3 | 18 |
| R-1013 | 6/8/2027 | Station | Cruiser | 2 | 12 |
| R-1014 | 6/8/2027 | Park | Mountain | 4 | 15 |
| R-1015 | 6/9/2027 | Pier | E-bike | 6 | 22 |
| R-1016 | 6/9/2027 | Station | Tandem | 1 | 18 |
| R-1017 | 6/10/2027 | Park | Cruiser | 3 | 12 |
| R-1018 | 6/10/2027 | Pier | Mountain | 2 | 15 |
| R-1019 | 6/11/2027 | Station | E-bike | 4 | 22 |
| R-1020 | 6/11/2027 | Park | Cruiser | 5 | 12 |

*Archive*: a table named *OldRates* in A1:D6:

| Bike Type | Rate 2025 | Rate 2026 | Notes |
|---|---|---|---|
| Cruiser | 10 | 11 | |
| Mountain | 13 | 14 | Helmet included |
| E-bike | 20 | 21 | |
| Tandem | 16 | 17 | Two riders |
| Kids | 6 | 7 | |

**Tasks.**

1. **Rename the table on the *Rentals* worksheet to *Rentals*.**
   *Expected result:* table name = Rentals.
   *Objective:* Create and format tables.
2. **Add a column to the *Rentals* table named *Charge* that multiplies each rental's hours by its rate. Refer to the table's columns by name.**
   *Expected result:* G1 = "Charge"; G2:G21 calculated column `=[@Hours]*[@Rate]`.
   *Objective:* Add or remove table rows and columns; Use structured references in formulas.
3. **Configure the table so that the last row shows the average of the *Hours* column and the total of the *Charge* column.**
   *Expected result:* total row on; Hours total = Average (`SUBTOTAL(101,…)`), Charge total = Sum (`SUBTOTAL(109,…)`).
   *Objective:* Insert and configure total rows.
4. **Apply the *Light 9* table style. Shade alternate columns instead of alternate rows.**
   *Expected result:* style TableStyleLight9; Banded Columns on, Banded Rows off.
   *Objective:* Apply table styles; Configure table style options.
5. **Sort the table by *Location* in alphabetical order, then by *Charge* from largest to smallest.**
   *Expected result:* two-level sort: Location A–Z, then Charge descending.
   *Objective:* Sort data by multiple columns.
6. **Filter the table to show only E-bike and Tandem rentals that lasted more than 2 hours.**
   *Expected result:* Bike Type filter = E-bike, Tandem; Hours filter > 2; 5 records visible (R-1007, R-1011, R-1012, R-1015, R-1019).
   *Objective:* Filter records.
7. **In cell I1 of the *Rentals* worksheet, enter a formula that returns each location once, in alphabetical order.**
   *Expected result:* I1 = `=SORT(UNIQUE(Rentals[Location]))`, spilling Park, Pier, Station.
   *Objective:* SORT(); UNIQUE().
8. **In cell I5 of the *Rentals* worksheet, enter a formula that returns one line of text listing each bike type once, in alphabetical order, separated by a comma and a space.**
   *Expected result:* I5 = `=TEXTJOIN(", ",TRUE,SORT(UNIQUE(Rentals[Bike Type])))`, showing "Cruiser, E-bike, Mountain, Tandem".
   *Objective:* Format and modify text by using TEXTJOIN().
9. **In cell F1 of the *Archive* worksheet, enter a formula that counts the bike types that have no notes.**
   *Expected result:* F1 = `=COUNTBLANK(OldRates[Notes])` (or `=COUNTBLANK(D2:D6)`) = 3.
   *Objective:* Count cells by using COUNTBLANK().
10. **Convert the table on the *Archive* worksheet to a normal range. Keep its formatting.**
   *Expected result:* OldRates is no longer a table; cell formatting kept.
   *Objective:* Convert tables to cell ranges.
:::
