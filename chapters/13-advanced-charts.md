::: {.learning}
Learning Objectives

::: {.objectives}
1. Create and change dual-axis charts by plotting a series on a secondary axis.
2. Create and change combo charts that mix chart types.
3. Create and change histogram, box and whisker, waterfall, funnel and sunburst charts.
4. Choose the right one of these chart types for a set of data.
:::
:::

Lesson 6 of *Introduction to Excel* and chapter 6 of this book covered the everyday chart types: column, bar, line, pie and their relatives. MO-211 adds charts for special jobs: combining two kinds of data on one chart, showing how values are spread out, showing how a total builds up or narrows down, and showing a hierarchy. Most of these chart types build themselves from the data, so the skill to learn is laying out the data correctly and changing each chart's special options.

## Dual-axis and combo charts

### When you need two axes

Suppose you chart monthly revenue (in the hundreds of thousands) and the number of orders (in the hundreds) on one column chart. The order columns are too small to see, because both series share one vertical axis. A **dual-axis chart** fixes this by plotting one series against a **secondary vertical axis** on the right side, with its own scale.

A **combo chart** mixes chart types, such as columns for revenue and a line for orders. The two ideas usually go together: a combo chart with the line on a secondary axis is the classic dual-axis chart.

### Creating a combo chart

1. Select the data, including the labels.
2. Choose **Insert › Insert Combo Chart** (in the Charts group) and pick one:
   - **Clustered Column - Line**: the last series as a line, on the same axis.
   - **Clustered Column - Line on Secondary Axis**: the last series as a line, on a secondary axis.
   - **Stacked Area - Clustered Column**.
   - **Create Custom Combo Chart**, to choose each series' type and axis yourself.

The custom option opens the **Combo** page of the **Insert Chart** dialog box. It lists each series with a **Chart Type** drop-down and a **Secondary Axis** check box. The preview updates as you choose.

### Changing an existing chart

To turn an existing chart into a combo or dual-axis chart, select it and choose **Chart Design › Change Chart Type**, then choose **Combo** at the bottom of the list. Set each series' type and check **Secondary Axis** for the series that needs its own scale.

To move just one series to the secondary axis without changing types, double-click that series (or select it in **Format › Current Selection**). In the **Format Data Series** pane, under **Series Options**, choose **Plot Series On › Secondary Axis**.

### Labeling the secondary axis

A second axis needs a title so readers know which scale is which. Choose **Chart Design › Add Chart Element › Axis Titles › Secondary Vertical**, then type the title. You can also format the secondary axis like any other axis: double-click it to set its minimum, maximum and number format.

::: {.tip}
Tasks describe the result: "Modify the chart so the *Orders* series is displayed as a line and uses its own vertical scale on the right side of the chart." That's two settings for one series: **Line** type and **Secondary Axis**. Make sure you change only that series.
:::

::: {.caution}
Not every chart type can be combined. Pie charts, the chart types in the rest of this chapter, and 3-D charts can't be part of a combo chart. Combos are usually columns, lines and areas.
:::

## Histograms and box and whisker charts

These two **statistic charts** show how values are *distributed*: where most of them fall, how spread out they are, and whether any are unusual. Both are under **Insert › Insert Statistic Chart**.

### Histograms

A **histogram** groups numbers into ranges, called **bins**, and draws a column for each bin showing how many values fall in it. Use it for questions like "How are test scores spread out?" or "How many orders fall in each price range?"

To create one, select a single column of numbers (with or without its heading) and choose **Insert › Insert Statistic Chart › Histogram**. Excel chooses the bins automatically. Don't create a separate table of counts. The histogram counts the raw data itself.

To control the bins, double-click the horizontal axis to open **Format Axis**. Under **Axis Options › Bins**:

| Option | Effect |
|---|---|
| **By Category** | Counts each text category instead of number ranges. |
| **Automatic** | Lets Excel choose the bins. |
| **Bin width** | Sets the size of each range, such as 10 for 60–70, 70–80 and so on. |
| **Number of bins** | Sets how many bins, and Excel works out the width. |
| **Overflow bin** | Puts every value above a cutoff in one last bin, such as *>100*. |
| **Underflow bin** | Puts every value at or below a cutoff in one first bin, such as *≤50*. |

The axis labels read like *[60, 70]* and *(70, 80]*. A square bracket means the number is included, and a parenthesis means it isn't.

The **Pareto** chart, on the same menu, is a histogram sorted from the largest column to the smallest, with a line showing the cumulative percentage.

### Box and whisker charts

A **box and whisker** chart summarizes a set of numbers in one shape, and it makes it easy to compare several sets side by side:

- The **box** spans the middle half of the values, from the first quartile (25th percentile) to the third quartile (75th percentile).
- The **line across the box** is the **median**.
- The **X** marks the **mean**.
- The **whiskers** reach to the lowest and highest values that aren't outliers.
- **Dots** beyond the whiskers are **outliers**: values more than 1.5 times the box's height away from the box.

To create one, select the data and choose **Insert › Insert Statistic Chart › Box and Whisker**. For one box per group, such as test scores for each class, arrange the data in two columns: one for the group's name and one for the values. Each value is a row, and Excel draws a box for each group. Several numeric columns, one per series, give several boxes in each category.

Double-click a box to open **Format Data Series**. Its **Series Options** include:

- **Show inner points**: shows every value as a dot.
- **Show outlier points**: shows or hides the outlier dots.
- **Show mean markers** and **Show mean line**: show the X, and a line connecting the means of the boxes.
- **Quartile Calculation**: **Exclusive median** or **Inclusive median**, which changes how the quartiles are calculated when there's an odd number of values.

::: {.tip}
"Create a chart that displays the median, quartiles and outliers of the scores" means a box and whisker chart. "Create a chart that shows how many scores fall in each range of 10 points" means a histogram with a bin width of 10.
:::

## Waterfall charts

A **waterfall** chart shows how a starting value is changed by a series of increases and decreases to reach a final value. Each change is a floating column that starts where the previous one ended. Use it for questions like "How did we get from revenue to net income?" or "What changed our cash balance this month?"

### Creating a waterfall chart

1. Lay out the data in two columns: labels and amounts. Increases are positive and decreases are negative. Include the starting value, and the subtotals and ending value if you want them shown as full columns.

   | Item | Amount |
   |---|---|
   | Starting cash | 42,000 |
   | Sales | 68,500 |
   | Payroll | -31,200 |
   | Rent | -8,000 |
   | Supplies | -6,750 |
   | Ending cash | 64,550 |

2. Select the data and choose **Insert › Insert Waterfall, Funnel, Stock, Surface, or Radar Chart › Waterfall**.

### Setting totals

At first, Excel draws every row as a floating change, including the starting and ending balances. To make a column start from zero as a full total:

1. Click the column once to select the series, then click it again to select only that **data point**.
2. Right-click it and choose **Set as Total**, or check **Set as total** in the **Format Data Point** pane.

Do this for the starting value, the ending value and any subtotals. The legend shows **Increase**, **Decrease** and **Total**, each with its own color. To change a color, click the legend entry for it once, then again to select just that entry, and change its fill.

In the **Format Data Series** pane, **Show connector lines** draws the thin lines between columns.

::: {.caution}
"Set as Total" applies to one data point, so be sure only that column is selected (the others fade) before you choose it. If the ending total looks like it floats above the axis, it hasn't been set as a total.
:::

## Funnel and sunburst charts

### Funnel charts

A **funnel** chart shows values that shrink from stage to stage of a process, drawn as centered bars from the largest at the top to the smallest at the bottom. Use it for a sales pipeline (leads → qualified → proposals → deals) or a sign-up process (visitors → sign-ups → active users).

Lay out the data as stages and values, in the order the process runs, usually from largest to smallest. Select it and choose **Insert › Insert Waterfall, Funnel, Stock, Surface, or Radar Chart › Funnel**.

Each bar is labeled with its value. To show percentages instead, add a column that calculates each stage as a percentage of the first, and chart that.

### Sunburst charts

A **sunburst** chart shows **hierarchical** data as rings. The inner ring is the top level of the hierarchy, and each ring outward breaks the one inside it into parts. Use it for data with categories inside categories, such as sales by region, then state, then city, or a budget by department, then team.

Lay out the data with one column for each level, from the top level on the left, and the values in the last column. Repeat higher-level labels on each row:

| Region | State | City | Sales |
|---|---|---|---|
| West | California | Fresno | 180,000 |
| West | California | San Diego | 240,000 |
| West | Oregon | Salem | 95,000 |
| East | New York | Albany | 130,000 |
| East | Maine | Portland | 70,000 |

Select the data and choose **Insert › Insert Hierarchy Chart › Sunburst**.

The **Treemap** chart, on the same menu, shows the same kind of data as nested rectangles.

::: {.note}
These chart types (histogram, Pareto, box and whisker, waterfall, funnel, sunburst and treemap) are newer than the others. They have fewer options. For example, they have no Quick Layouts and can't use a secondary axis or join a combo chart. Chart styles, colors, titles, data labels and alt text all work as usual.
:::

### Choosing the right chart

| The task describes | Use |
|---|---|
| Two series with very different scales on one chart | A combo chart with a **secondary axis** |
| How many values fall in each range | **Histogram** |
| Median, quartiles and outliers, or comparing spreads | **Box and whisker** |
| A starting value, changes and an ending value | **Waterfall** |
| Stages of a process that narrow | **Funnel** |
| Categories nested inside categories | **Sunburst** (or treemap) |

## Practice

::: {.simmy-placeholder #ch13-practice covers="MO-211 Manage advanced charts and tables: Create and modify advanced charts (dual-axis charts; Box & Whisker, Combo, Funnel, Histogram, Sunburst, and Waterfall charts)"}
**Simmy assessment goes here.** Exam-style tasks on combo and dual-axis charts, histograms, box and whisker, waterfall, funnel and sunburst charts. When a student misses a task, Simmy builds the AI prompt (the task as worded, what the student did, and the correct result).

**Starting data.** A workbook named *Riverbend Outfitters* with these sheets:

*Monthly* (A1:C13): Month, Revenue, Orders. Jan–Dec; Revenue between 182,000 and 311,000; Orders between 410 and 690. An existing clustered column chart plots both series on one axis.

*Scores* (A1:B61): Class (Section A, Section B, Section C), Score; 60 rows, 20 per section; scores from 41 to 99, with Section C including two very low scores (41, 44).

*Cash* (A1:B7):

| Item | Amount |
|---|---|
| Opening balance | 58,000 |
| Online sales | 94,300 |
| Store sales | 61,750 |
| Payroll | -72,400 |
| Inventory | -48,900 |
| Ending balance | 92,750 |

*Pipeline* (A1:B6): Stage, Count: Website visits 18,400; Product views 7,250; Added to cart 2,180; Checkout started 1,040; Purchased 765.

*Catalog* (A1:D13): Department, Category, Product line, Sales; 12 rows across 3 departments (Camping, Water, Apparel), 2 categories each, 2 product lines per category.

**Tasks.**

1. **On the *Monthly* worksheet, change the chart so that *Orders* is displayed as a line on its own vertical axis on the right side of the chart, and *Revenue* remains as columns.**
   *Expected result:* combo chart; Revenue clustered column on the primary axis; Orders line on the secondary axis.
   *Objective:* Create and modify dual-axis charts; Combo charts.
2. **Add the title *Orders* to the vertical axis on the right side of the chart.**
   *Expected result:* secondary vertical axis title "Orders".
   *Objective:* Create and modify dual-axis charts.
3. **On the *Scores* worksheet, create a chart that shows the median, quartiles and outliers of the scores for each section. Display the mean line.**
   *Expected result:* box and whisker chart from A1:B61; one box per section; Show mean line on.
   *Objective:* Box & Whisker charts.
4. **On the *Scores* worksheet, create a chart that shows how many scores fall in each 10-point range, with all scores of 50 or below in one bin.**
   *Expected result:* histogram of B2:B61; bin width 10; underflow bin at 50.
   *Objective:* Histogram charts.
5. **On the *Cash* worksheet, create a chart that shows how the opening balance changes to the ending balance. Display the opening and ending balances as full columns that start from zero.**
   *Expected result:* waterfall chart of A1:B7; Opening balance and Ending balance data points Set as Total.
   *Objective:* Waterfall charts.
6. **On the *Pipeline* worksheet, create a chart that shows how the number of shoppers narrows at each stage.**
   *Expected result:* funnel chart of A1:B6.
   *Objective:* Funnel charts.
7. **On the *Catalog* worksheet, create a chart that shows sales by department, category and product line as concentric rings. Add the chart title *Sales by Department*.**
   *Expected result:* sunburst chart of A1:D13; title "Sales by Department".
   *Objective:* Sunburst charts.
:::
