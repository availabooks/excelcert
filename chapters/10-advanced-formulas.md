::: {.learning}
Learning Objectives

::: {.objectives}
1. Write nested logical formulas with IFS and SWITCH alongside IF, AND, OR and NOT.
2. Sum, count, average and find maximums and minimums with several criteria, using SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS and MINIFS.
3. Name values inside a formula with LET.
4. Look up data with INDEX and MATCH, and choose between them, XLOOKUP and HLOOKUP.
5. Filter data with FILTER and sort it with SORTBY.
6. Add working days with WORKDAY, and combine it with WEEKDAY.
:::
:::

*Introduction to Excel* taught you many of the functions on MO-211. Lessons 2–5 covered PMT and NPER; IF, AND, OR and NOT; COUNTIF, SUMIF and AVERAGEIF with one condition; XLOOKUP, VLOOKUP and HLOOKUP; and NOW, TODAY and WEEKDAY. This chapter adds the functions those lessons didn't cover, including the versions of the conditional functions that take several conditions, and INDEX and MATCH. It also focuses on the skill MO-211 cares about most: **nesting** functions inside each other to answer a question in one formula.

## IFS, SWITCH and nested logic

### A quick review of nesting

A **nested** function is a function used as an argument to another function. You've already written formulas like these:

```text
=IF(AND(B2>=90, C2="Yes"), "Honors", "Standard")
=IF(B2>=90, "A", IF(B2>=80, "B", IF(B2>=70, "C", "F")))
```

The second formula works, but each extra grade adds another IF and another closing parenthesis. IFS and SWITCH do the same job with flatter formulas.

### IFS

`IFS(test1, value1, [test2, value2], …)` checks each test in order and returns the value paired with the **first** test that's TRUE.

```text
=IFS(B2>=90, "A", B2>=80, "B", B2>=70, "C", B2>=60, "D", TRUE, "F")
```

Two things to remember:

- **Order matters.** IFS stops at the first TRUE test. If you put `B2>=60` first, a score of 95 would return "D".
- **IFS has no "otherwise" argument.** If no test is TRUE, it returns `#N/A`. To catch everything else, end with `TRUE` as the last test, as in the formula above.

### SWITCH

`SWITCH(expression, value1, result1, [value2, result2], …, [default])` compares one expression with a list of exact values and returns the result for the one that matches. A final unpaired argument is the **default**, returned when nothing matches.

```text
=SWITCH(C2, "N", "North", "S", "South", "E", "East", "W", "West", "Unknown")
=SWITCH(WEEKDAY(A2), 1, "Weekend", 7, "Weekend", "Weekday")
```

Use **SWITCH** when you're matching one value against a list of exact options. Use **IFS** when each test is a different comparison, like ranges of scores. Without a default, SWITCH returns `#N/A` when nothing matches.

### NOT inside AND and OR

Lesson 3 introduced `NOT(logical)`, which reverses TRUE and FALSE. On the exam it usually appears inside AND or OR, to say "and this is *not* the case":

```text
=IF(AND(D2>=3, NOT(E2="Probation")), "Eligible", "Not eligible")
=IF(NOT(ISBLANK(F2)), "Submitted", "Missing")
```

`NOT(E2="Probation")` means the same as `E2<>"Probation"`. Either is fine unless a task asks for NOT.

### Putting it together

MO-211 tasks often combine several functions. Read the task and break it into parts:

> "In G2, enter a formula that returns *Bonus* if the employee's sales are over 50,000 and they are not in the *Training* group, *Review* if their sales are under 20,000, and *None* otherwise."

1. The first condition has two parts joined by *and*, one of them negative: `AND(E2>50000, NOT(F2="Training"))`.
2. There are three outcomes, so use IFS (or nested IFs).
3. "Otherwise" means a final `TRUE` test.

```text
=IFS(AND(E2>50000, NOT(F2="Training")), "Bonus", E2<20000, "Review", TRUE, "None")
```

::: {.tip}
Build long formulas a piece at a time. Type the inner part, such as the AND, in a spare cell to check that it returns TRUE and FALSE where you expect, then copy it into the full formula and delete the spare cell. The exam grades only the cell the task names.
:::

::: {.note}
The *Perform data analysis* objectives also ask you to "forecast data by using AND, IF and NPER" and to calculate with PMT. Those functions are in Lessons 2 and 3 of *Introduction to Excel*. On the exam they appear in nested formulas, such as `=IF(NPER(B3/12, -B4, B2)<=60, "Within 5 years", "Longer")`.
:::

## Conditional functions with several criteria

Lesson 4 of *Introduction to Excel* taught COUNTIF, SUMIF and AVERAGEIF, which each check **one** condition. MO-211 adds five functions that check **one or more** conditions. A row counts only when it meets every condition.

| Function | Returns |
|---|---|
| **SUMIFS** | The total of the values that meet all the conditions |
| **COUNTIFS** | How many rows meet all the conditions |
| **AVERAGEIFS** | The average of the values that meet all the conditions |
| **MAXIFS** | The largest value that meets all the conditions |
| **MINIFS** | The smallest value that meets all the conditions |

### The arguments

```text
SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], …)
AVERAGEIFS(average_range, criteria_range1, criteria1, [criteria_range2, criteria2], …)
MAXIFS(max_range, criteria_range1, criteria1, [criteria_range2, criteria2], …)
MINIFS(min_range, criteria_range1, criteria1, [criteria_range2, criteria2], …)
COUNTIFS(criteria_range1, criteria1, [criteria_range2, criteria2], …)
```

The range being measured comes **first**, followed by **pairs**: a range to check, then the condition for that range. You can add up to 127 pairs. COUNTIFS has no range to measure, because it only counts, so it starts with the first pair. Every range must be the same size.

For a table *Sales* with the columns *Region*, *Rep*, *Product* and *Amount*:

```text
=SUMIFS(Sales[Amount], Sales[Region], "West", Sales[Product], "Kayak")
=COUNTIFS(Sales[Region], "West", Sales[Amount], ">=1000")
=AVERAGEIFS(Sales[Amount], Sales[Rep], H2)
=MAXIFS(Sales[Amount], Sales[Region], "West")
=MINIFS(Sales[Amount], Sales[Region], "West", Sales[Product], "Kayak")
```

The first formula totals the West region's kayak sales. The second counts West sales of 1,000 or more. The third averages the sales of the rep named in H2. A function with one pair, like the third, works just like its -IF version, apart from the order of the arguments.

### Writing criteria

Criteria work the same in all the -IF and -IFS functions:

- **Text or numbers** to match exactly: `"West"`, `500`.
- **Comparisons** in quotation marks: `">=1000"`, `"<>Closed"`.
- **A comparison with a cell**, joined with **&**: `">"&H3`.
- **Wildcards**: `"K*"` (starts with K), `"*kit*"` (contains *kit*), `"?"` (any one character).

To set a range of values, such as amounts from 500 to 999, check the **same** column twice:

```text
=COUNTIFS(Sales[Amount], ">=500", Sales[Amount], "<1000")
=MAXIFS(Sales[Amount], Sales[Region], H2, Sales[Amount], "<"&H3)
```

When no rows match, SUMIFS, COUNTIFS, MAXIFS and MINIFS return **0**. AVERAGEIFS returns `#DIV/0!`, because it can't average nothing.

::: {.tip}
The order of arguments is the most common mistake. SUMIF and AVERAGEIF put the range being totaled *last*, but SUMIFS, AVERAGEIFS, MAXIFS and MINIFS put it *first*. Excel shows each argument's name in a tooltip as you type, so check it.
:::

## LET

`LET(name1, value1, [name2, value2], …, calculation)` gives names to values or calculations *inside* a formula, then uses the names in a final calculation. It makes long formulas shorter and easier to read, and it calculates each named part only once.

Without LET, a formula might repeat the same calculation:

```text
=IF(SUM(B2:D2)*1.08>500, SUM(B2:D2)*1.08*0.9, SUM(B2:D2)*1.08)
```

With LET, you name it once:

```text
=LET(total, SUM(B2:D2)*1.08, IF(total>500, total*0.9, total))
```

Read it as: "Let *total* be SUM(B2:D2)×1.08. Then, if total is over 500, return total×0.9; otherwise return total."

You can define several names. Each name can use the ones before it:

```text
=LET(subtotal, B2*C2, tax, subtotal*$H$1, subtotal + tax)
```

Rules for names:

- They must start with a letter and can't look like a cell reference. `taxRate` and `total` are fine, but `A1` and `tax1` are not, because TAX is a column.
- They work only inside that formula.
- The **last** argument is always the calculation that gives the result. LET needs an odd number of arguments.

::: {.tip}
Tasks may say "use a function that assigns a name to the calculation result." That means LET. Make sure your formula uses each name in the final calculation.
:::

## INDEX and MATCH

Lesson 4 taught three lookup functions: XLOOKUP, VLOOKUP and HLOOKUP. MO-211 adds two more that are usually used together. **MATCH** finds *where* a value is, and **INDEX** returns the value *at* a position.

### MATCH

`MATCH(lookup_value, lookup_array, [match_type])` returns the **position** of a value in a single row or column: 1 for the first cell, 2 for the second, and so on. It doesn't return the value itself.

| match_type | Finds |
|---|---|
| **0** | An exact match. Use this almost always. |
| **1** (the default) | The largest value that's less than or equal to *lookup_value*. The list must be sorted in ascending order. |
| **-1** | The smallest value that's greater than or equal to *lookup_value*. The list must be sorted in descending order. |

If B2:B6 holds *Ana*, *Ravi*, *Nora*, *Ken* and *Lina*:

```text
=MATCH("Nora", B2:B6, 0)     3, because Nora is the third name
=MATCH("Zoe", B2:B6, 0)      #N/A, because Zoe isn't in the list
```

::: {.caution}
Leaving out *match_type* means **1**, not an exact match. On unsorted data, `=MATCH("Nora", B2:B6)` can return a wrong position without any error. Always type the 0.
:::

### INDEX

`INDEX(array, row_num, [column_num])` returns the value at a position in a range. For a single column, give only the row number. For a block of several columns, give both.

```text
=INDEX(D2:D6, 3)          the third value in D2:D6
=INDEX(B2:F6, 3, 2)       the value in the third row and second column of B2:F6, which is C4
```

### INDEX and MATCH together

Put MATCH inside INDEX: MATCH finds the row, and INDEX returns the value in that row of another column.

```text
=INDEX(Staff[Department], MATCH("Nora", Staff[Name], 0))
=INDEX(Staff[Salary], MATCH(H2, Staff[ID], 0))
```

Read the first formula from the inside out: "Find Nora's position in the *Name* column, then return the *Department* in that position."

INDEX and MATCH does the same job as XLOOKUP, and unlike VLOOKUP, it can return a value from a column to the *left* of the column it searches. To look up by both a row and a column, use two MATCHes:

```text
=INDEX(B2:M5, MATCH("Costs", A2:A5, 0), MATCH("Apr", B1:M1, 0))
```

This finds the *Costs* row and the *Apr* column, and returns the value where they cross.

### Choosing a lookup function

| Function | Use it when |
|---|---|
| **XLOOKUP** | You have a choice. It searches rows or columns, defaults to an exact match and returns from any side. |
| **INDEX and MATCH** | A task asks for a function that "returns the position of a value" or "returns a value at a position," or you need a row-and-column lookup. |
| **VLOOKUP** | A task asks for a function that searches the first column of a range. |
| **HLOOKUP** | A task asks for a function that searches the first *row* of a range, such as months across the top. Its arguments match VLOOKUP's, with *row_index_num* in place of *col_index_num*: `=HLOOKUP("Apr", B1:M4, 3, FALSE)`. |

Tasks that require a particular function describe it this way. When a task names only the result, any function that returns the right value gets credit.

## FILTER and SORTBY

FILTER and SORTBY are dynamic array functions, like SORT and UNIQUE (chapter 5). They return a whole range of results that spills from one cell.

### FILTER

`FILTER(array, include, [if_empty])` returns the rows (or columns) of *array* where *include* is TRUE.

| Argument | Meaning |
|---|---|
| *array* | The data to return, such as a whole table or some of its columns. |
| *include* | A condition that's TRUE or FALSE for each row, the same height as *array*. |
| *if_empty* | What to return when no rows match, such as `"None"`. Without it, FILTER returns `#CALC!` when nothing matches. |

```text
=FILTER(Sales, Sales[Region]="West")
=FILTER(Sales[[Rep]:[Amount]], Sales[Amount]>=1000, "No sales over 1,000")
=FILTER(Sales, Sales[Region]=H1, "None")
```

To combine conditions, put each one in parentheses:

- **Multiply** them for *and*: both must be true.
- **Add** them for *or*: either can be true.

```text
=FILTER(Sales, (Sales[Region]="West")*(Sales[Amount]>1000))
=FILTER(Sales, (Sales[Product]="Kayak")+(Sales[Product]="Canoe"))
```

This works because TRUE counts as 1 and FALSE as 0. A product is 1 only when both conditions are 1, and a sum is 0 only when both conditions are 0.

::: {.caution}
AND and OR don't work inside FILTER's *include* argument. They return one TRUE or FALSE for the whole range instead of one for each row. Use `*` and `+` instead.
:::

### SORTBY

`SORTBY(array, by_array1, [sort_order1], [by_array2, sort_order2], …)` sorts *array* by one or more other ranges.

```text
=SORTBY(Staff[Name], Staff[Salary], -1)
=SORTBY(Staff, Staff[Department], 1, Staff[Salary], -1)
```

The first formula lists names from highest salary to lowest, without showing the salaries. The second sorts the whole table by department, A to Z, and by salary from highest to lowest within each department.

SORT (chapter 5) sorts by a column *number* inside the array. SORTBY sorts by *ranges*, which has two advantages:

- You can sort by a column that isn't in the result, as in the first example.
- You can sort by several columns, each with its own order, as in the second.

Each *by_array* must be the same height as *array*. Sort order is **1** for ascending (the default) or **-1** for descending.

### Combining them

Dynamic array functions nest well:

```text
=SORTBY(FILTER(Sales, Sales[Region]="West"), FILTER(Sales[Amount], Sales[Region]="West"), -1)
=SORT(FILTER(Sales[[Rep]:[Amount]], Sales[Amount]>1000), 2, -1)
```

The second formula is shorter because SORT sorts by a column number of the filtered result. Use SORTBY when you need to sort by something that isn't in the result.

## WORKDAY and WEEKDAY

Lesson 5 of *Introduction to Excel* covered dates, TODAY, NOW and WEEKDAY. MO-211 adds WORKDAY, and it tests WEEKDAY inside other functions.

### WORKDAY

`WORKDAY(start_date, days, [holidays])` returns the date that is a number of **working days** before or after a start date. It skips Saturdays, Sundays and any dates you list as holidays.

```text
=WORKDAY(A2, 10)                  10 working days after A2
=WORKDAY(A2, 10, Holidays[Date])  the same, also skipping listed holidays
=WORKDAY(A2, -5)                  5 working days before A2
```

The start date itself isn't counted. WORKDAY returns a serial number, so format the cell as a date if it shows a number like 46213.

::: {.tip}
"Calculate the due date, 15 business days after the order date, excluding the holidays listed on the *Holidays* worksheet" is a WORKDAY task. Use the holiday range as the third argument, with absolute references (or a table reference) so the range doesn't shift when you copy the formula down.
:::

### WEEKDAY in nested formulas

As a reminder from Lesson 5, `WEEKDAY(serial_number, [return_type])` returns a number for the day of the week. With *return_type* **2**, Monday is 1 and Sunday is 7, so weekends are 6 and 7 and a weekend check is a single comparison:

```text
=IF(WEEKDAY(A2, 2)>5, "Weekend", "Weekday")
=IF(WEEKDAY(WORKDAY(A2, 10), 2)=5, "Friday delivery", "")
```

The second formula finds the date 10 working days after A2 and checks whether it's a Friday.

## Practice

::: {.simmy-placeholder #ch10-practice covers="MO-211 Create advanced formulas and macros: Perform logical operations in formulas (IF, IFS, SWITCH, AND, OR, NOT, SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS, LET); Look up data by using functions (INDEX, MATCH, HLOOKUP); Use advanced date and time functions (WEEKDAY, WORKDAY); Perform data analysis (FILTER, SORTBY)"}
**Simmy assessment goes here.** Exam-style tasks on IFS, SWITCH, NOT, SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS, LET, INDEX, MATCH, HLOOKUP, FILTER, SORTBY, WEEKDAY and WORKDAY, with nesting. When a student misses a task, Simmy builds the AI prompt (the task as worded, what the student did, and the correct result).

**Starting data.** A workbook named *Brightline Staffing* with sheets *Placements*, *Rates* and *Holidays*.

*Placements*: a table named *Placements* (A1:G16):

| ID | Worker | Client | Type | Start | Hours | Score |
|---|---|---|---|---|---|---|
| P-01 | Ana Morales | Hartwell | Contract | 9/1/2027 | 320 | 92 |
| P-02 | Ravi Singh | Kestrel | Temp | 9/3/2027 | 80 | 67 |
| P-03 | Nora Walsh | Hartwell | Temp | 9/6/2027 | 120 | 85 |
| P-04 | Ken Ito | Orchard | Contract | 9/8/2027 | 400 | 78 |
| P-05 | Lina Haddad | Kestrel | Direct | 9/10/2027 | 0 | 95 |
| P-06 | Luc Moreau | Orchard | Temp | 9/13/2027 | 60 | 54 |
| P-07 | Maya Torres | Hartwell | Contract | 9/15/2027 | 280 | 88 |
| P-08 | Liam Okafor | Orchard | Temp | 9/17/2027 | 140 | 73 |
| P-09 | Ava Chen | Kestrel | Contract | 9/20/2027 | 360 | 81 |
| P-10 | Noah Patel | Hartwell | Direct | 9/22/2027 | 0 | 90 |
| P-11 | Zoe Lindqvist | Orchard | Contract | 9/24/2027 | 300 | 69 |
| P-12 | Eli Brooks | Kestrel | Temp | 9/27/2027 | 100 | 77 |
| P-13 | Isla Romero | Hartwell | Temp | 9/29/2027 | 40 | 58 |
| P-14 | Owen Fitzgerald | Orchard | Direct | 10/1/2027 | 0 | 84 |
| P-15 | Ruby Nakamura | Kestrel | Contract | 10/4/2027 | 380 | 93 |

*Rates* (A1:E3): row 1 holds the types Contract, Temp, Direct in B1:D1 (A1 "Type"); row 2 "Hourly" 48, 32, 0; row 3 "Fee %" 0.10, 0.15, 0.20.

*Holidays*: a table named *Holidays* with one column, Date: 9/6/2027, 10/11/2027, 11/11/2027, 11/25/2027.

On *Placements*, cell P11 holds the text *Ava Chen*.

**Tasks.**

1. **In H2 of the *Placements* table, add a column named *Rating* that returns "Excellent" for scores of 90 or more, "Good" for 75 to 89, "Fair" for 60 to 74, and "Poor" otherwise. Use a single function without nesting IF.**
   *Expected result:* H1 "Rating"; `=IFS([@Score]>=90,"Excellent",[@Score]>=75,"Good",[@Score]>=60,"Fair",TRUE,"Poor")`.
   *Objective:* Perform logical operations by using IFS().
2. **Add a column named *Code* that returns "C" for Contract, "T" for Temp and "D" for Direct, using a function that compares the type with a list of values.**
   *Expected result:* I1 "Code"; `=SWITCH([@Type],"Contract","C","Temp","T","Direct","D")`.
   *Objective:* Perform logical operations by using SWITCH().
3. **Add a column named *Review* that returns "Yes" when a placement's score is below 70 and its type is not Direct, and "No" otherwise.**
   *Expected result:* J1 "Review"; `=IF(AND([@Score]<70,NOT([@Type]="Direct")),"Yes","No")`. Yes for P-02, P-06, P-11, P-13.
   *Objective:* Perform logical operations by using AND(), NOT(), IF().
4. **In cell Q2, enter a formula that returns the highest score for Hartwell placements. In Q3, return the lowest hours for Contract placements.**
   *Expected result:* Q2 `=MAXIFS(Placements[Score],Placements[Client],"Hartwell")` = 92; Q3 `=MINIFS(Placements[Hours],Placements[Type],"Contract")` = 280.
   *Objective:* MAXIFS(); MINIFS().
5. **In cell Q7, return the total hours of Contract placements with the client Orchard. In Q8, return how many Temp placements have a score of at least 70. In Q9, return the average score of Kestrel placements with more than 0 hours.**
   *Expected result:* Q7 `=SUMIFS(Placements[Hours],Placements[Client],"Orchard",Placements[Type],"Contract")` = 700; Q8 `=COUNTIFS(Placements[Type],"Temp",Placements[Score],">=70")` = 3; Q9 `=AVERAGEIFS(Placements[Score],Placements[Client],"Kestrel",Placements[Hours],">0")` = 79.5.
   *Objective:* Perform logical operations by using SUMIFS(), COUNTIFS(), AVERAGEIFS().
6. **In cell Q11, return the client of the worker named in cell P11. Use a function that returns the position of a value in a list, inside a function that returns the value at a position.**
   *Expected result:* Q11 `=INDEX(Placements[Client],MATCH(P11,Placements[Worker],0))` = Kestrel.
   *Objective:* Look up data by using MATCH(), INDEX().
7. **Add a column named *Pay* that looks up the hourly rate for the placement's type on the *Rates* worksheet and multiplies it by the hours. Use a function that searches across the first row of a range.**
   *Expected result:* K1 "Pay"; `=HLOOKUP([@Type],Rates!$B$1:$D$3,2,FALSE)*[@Hours]`.
   *Objective:* Look up data by using HLOOKUP().
8. **In cell Q5, enter a formula that multiplies the total hours of Hartwell placements by 32, then returns that amount minus 10 percent if it is more than 20,000. Assign the name *amt* to the amount within the formula.**
   *Expected result:* Q5 `=LET(amt,SUMIFS(Placements[Hours],Placements[Client],"Hartwell")*32,IF(amt>20000,amt*0.9,amt))`; 760 hours × 32 = 24,320, minus 10 percent = 21,888.
   *Objective:* Perform logical operations by using LET().
9. **In cell S1, enter a formula that returns the names of the workers in Contract placements, sorted from highest score to lowest. Do not include the scores in the result.**
   *Expected result:* S1 `=SORTBY(FILTER(Placements[Worker],Placements[Type]="Contract"),FILTER(Placements[Score],Placements[Type]="Contract"),-1)`, spilling Ruby Nakamura, Ana Morales, Maya Torres, Ava Chen, Ken Ito, Zoe Lindqvist.
   *Objective:* Filter data by using FILTER(); Sort data by using SORTBY().
10. **Add a column named *Ready* that returns the date 10 working days after the start date, skipping the dates in the *Holidays* table.**
   *Expected result:* L1 "Ready"; `=WORKDAY([@Start],10,Holidays[Date])`, formatted as a date.
   *Objective:* Calculate dates by using WORKDAY().
11. **Add a column named *Start Day* that returns 1 for a start on Monday through 7 for a start on Sunday.**
   *Expected result:* M1 "Start Day" … `=WEEKDAY([@Start],2)`.
   *Objective:* Calculate dates by using WEEKDAY().
:::
