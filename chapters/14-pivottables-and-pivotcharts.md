::: {.learning}
Learning Objectives

::: {.objectives}
1. Create a PivotTable and arrange its fields to summarize data.
2. Change field selections, layout, totals and PivotTable options, and refresh the data.
3. Configure value field settings: the summary function, number format and Show Values As.
4. Group PivotTable data, add calculated fields, and filter with slicers.
5. Create PivotCharts, change their options and styles, and drill down into their details.
:::
:::

A **PivotTable** summarizes a large list in a few clicks. Given thousands of sales records, a PivotTable can total sales by region, then by product, then by quarter, and rearrange the summary as fast as you can drag a field. A **PivotChart** is a chart built on a PivotTable that changes along with it. Together they're about a quarter of MO-211, in the *Manage advanced charts and tables* domain. Lesson 11 of *Introduction to Excel* covers PivotTables, but it's outside the course's Lessons 1–10, so this chapter starts from the beginning.

## Creating a PivotTable

### Preparing the data

A PivotTable works best from a list that:

- has **one row of headings**, each column with a unique name
- has **one record per row**, with no blank rows or columns and no subtotal rows
- keeps **each column one kind of data**: all dates, all numbers or all text

Formatting the list as a table (Lesson 7) is the best start. When the table grows, the PivotTable's source grows with it.

### Inserting the PivotTable

1. Click any cell in the data.
2. Choose **Insert › PivotTable** (in some versions, **Insert › PivotTable › From Table/Range**).
3. Check the **Table/Range**. For a table, it's the table's name.
4. Choose where to put the PivotTable: **New Worksheet**, or **Existing Worksheet** with a starting cell.
5. Click **OK**.

Excel creates an empty PivotTable and opens the **PivotTable Fields** pane. **Insert › Recommended PivotTables** shows ready-made summaries instead, if you'd like a starting point.

### The four areas

The top of the **PivotTable Fields** pane lists every column of the source data as a **field**. The bottom has four **areas**. Drag fields into them to build the summary:

| Area | What it does | Example |
|---|---|---|
| **Rows** | Each different value becomes a row label. | *Region* lists North, South, East, West down the side. |
| **Columns** | Each different value becomes a column heading. | *Quarter* puts Q1–Q4 across the top. |
| **Values** | Numbers summarized for each row and column. | *Sales* summed for each region and quarter. |
| **Filters** | A drop-down above the PivotTable that filters the whole report. | *Year* to show one year at a time. |

Checking a field's box also adds it: text and date fields go to **Rows**, and number fields go to **Values**. Drag a field out of an area, or uncheck it, to remove it. Drag fields within an area to change their order. With two fields in Rows, such as *Region* then *Product*, the second is nested under the first.

::: {.tip}
Exam tasks describe the layout: "Create a PivotTable on a new worksheet that shows the total sales for each product category by quarter, with the categories down the side." That means *Category* in **Rows**, *Quarter* in **Columns** and *Sales* in **Values**, summarized as **Sum**.
:::

## Field selections and options

Click inside a PivotTable to see two tabs: **PivotTable Analyze** and **Design**. If the field list closes, choose **PivotTable Analyze › Field List** to reopen it.

### Sorting and filtering

- **Sort** row or column labels with the arrow on the **Row Labels** or **Column Labels** heading, or right-click a value and choose **Sort › Sort Largest to Smallest** to order rows by their totals.
- **Filter** with the same arrow: check or uncheck items, or use **Label Filters** (such as *begins with*) and **Value Filters** (such as *Top 10* or *greater than*).
- **Report filters** in the Filters area filter the whole PivotTable. Choose an item from the drop-down above it, or check **Select Multiple Items**.

### Refreshing

A PivotTable doesn't update automatically when the source data changes. Choose **PivotTable Analyze › Refresh** (**Alt+F5**), or **Refresh All** (**Ctrl+Alt+F5**) for every PivotTable in the workbook. If the source range itself has changed, for example if rows were added *below* a plain range, choose **Change Data Source** and select the new range. A source that's a table grows on its own.

### Layout and totals

The **Design** tab controls the PivotTable's layout and look:

| Command | Choices |
|---|---|
| **Subtotals** | **Do Not Show Subtotals**, **Show All Subtotals at Bottom of Group**, **Show All Subtotals at Top of Group** |
| **Grand Totals** | **Off for Rows and Columns**, **On for Rows and Columns**, **On for Rows Only**, **On for Columns Only** |
| **Report Layout** | **Compact Form** (nested fields in one column), **Outline Form** and **Tabular Form** (each field in its own column), **Repeat All Item Labels** |
| **Blank Rows** | Insert or remove a blank line after each item |
| **PivotTable Style Options** | **Row Headers**, **Column Headers**, **Banded Rows**, **Banded Columns** |
| **PivotTable Styles** | A gallery of styles, like table styles |

### PivotTable options

**PivotTable Analyze › Options** (or right-click › **PivotTable Options**) has more settings. The ones you're most likely to need:

- **Name**: the PivotTable's name, also editable in the **PivotTable Name** box at the left of the PivotTable Analyze tab.
- **Layout & Format › For empty cells show**: what to show where there's no data, such as `0`.
- **Layout & Format › Autofit column widths on update**: uncheck it to keep your column widths when the PivotTable refreshes.
- **Totals & Filters**: show or hide grand totals, and allow multiple filters per field.
- **Display › Show expand/collapse buttons** and **Classic PivotTable layout**.
- **Data › Refresh data when opening the file**.

::: {.caution}
Read the wording on totals carefully. "Grand totals for rows" are the totals at the right end of each row, and "grand totals for columns" are the totals at the bottom of each column. "Show the total for each region but not for each quarter," with regions down the side and quarters across the top, means **On for Rows Only**: each region's row gets a total at its right end, and there's no total row at the bottom. Check the result against what the task describes, because the wording is easy to mix up.
:::

## Value field settings

Each field in the **Values** area has its own settings. Click it in the Values area and choose **Value Field Settings**, or right-click a value in the PivotTable and choose **Value Field Settings**.

### Summarize Values By

The **Summarize Values By** tab chooses the calculation: **Sum**, **Count**, **Average**, **Max**, **Min**, **Product**, **Count Numbers**, **StdDev**, **Var** and others. Numbers default to **Sum** and text defaults to **Count**. If a numeric field shows *Count of Sales*, the column probably contains a blank or text cell. Change it to Sum here.

**Custom Name** at the top changes the heading, such as *Sum of Sales* to *Total Sales*. The name can't be exactly the same as a field name, so add a space or use different words.

### Show Values As

The **Show Values As** tab shows each value in relation to others instead of as a plain number:

| Show Values As | Each value becomes |
|---|---|
| **% of Grand Total** | Its share of the overall total |
| **% of Column Total** / **% of Row Total** | Its share of its column's or row's total |
| **% of Parent Row Total** | Its share of the group it's nested in |
| **Difference From** / **% Difference From** | Its change from a base item, such as the previous month |
| **Running Total In** | A cumulative total down a field, such as month by month |
| **Rank Largest to Smallest** | Its rank among the others |

Some choices need a **Base field** and **Base item**. For month-over-month change, choose **% Difference From**, base field *Month* and base item **(previous)**.

You can also add the same field to Values twice, once as a Sum and once as **% of Column Total**, to see both the amount and the share.

### Number format

Click **Number Format** in the Value Field Settings dialog box to format the whole field, such as Currency with no decimals. This format stays when the PivotTable is rearranged or refreshed. Formatting the cells with the Home tab doesn't always stay.

## Grouping and calculated fields

### Grouping dates

When you put a date field in Rows or Columns, Excel usually groups it automatically into **Years**, **Quarters** and **Months**. To change the grouping, right-click a date in the PivotTable and choose **Group**. In the **Grouping** dialog box, select one or more units in **By**: **Seconds**, **Minutes**, **Hours**, **Days**, **Months**, **Quarters** or **Years**. You can also set **Starting at** and **Ending at**. To group by weeks, choose only **Days** and set **Number of days** to 7.

### Grouping numbers

Right-click a number in a row or column field and choose **Group**. Set **Starting at**, **Ending at** and **By** (the size of each group). For example, ages grouped starting at 20, ending at 69, by 10 give *20-29*, *30-39* and so on.

### Grouping text items

To combine items into your own groups, such as states into sales territories, select the item labels (**Ctrl**+click them), right-click and choose **Group**. Excel creates a group named *Group1* and a new field with *2* added to its name (*State2*). Click the group label and type a new name. Repeat for the other groups.

To remove a grouping, right-click it and choose **Ungroup**. The **Group Selection**, **Ungroup** and **Group Field** commands are also on the **PivotTable Analyze** tab.

### Calculated fields

A **calculated field** is a new field whose values come from a formula using other fields. For example, *Profit* is *Revenue* minus *Cost*.

1. Click in the PivotTable and choose **PivotTable Analyze › Fields, Items, & Sets › Calculated Field**.
2. Type a **Name**, such as *Profit*.
3. Build the **Formula**. Double-click fields in the list (or click **Insert Field**) and type operators: `=Revenue-Cost`.
4. Click **Add**, then **OK**.

The new field appears in the field list and is added to Values, usually as *Sum of Profit*.

::: {.caution}
A calculated field works on the *sums* of the fields, not row by row. `=Revenue/Units` gives total revenue divided by total units for each group, which is correct for an average price. A formula like `=Units*Price` multiplies the summed units by the summed prices, which is usually wrong. For row-by-row results, add a column to the source data instead.
:::

To change or delete a calculated field, open the same dialog box, choose the field from the **Name** list, and click **Modify** or **Delete**.

## Slicers

A **slicer** is a set of buttons that filters a PivotTable. It works like a filter but shows which items are selected, so readers can see and change the filter with one click.

### Inserting slicers

Click in the PivotTable and choose **PivotTable Analyze › Insert Slicer**. Check one or more fields and click **OK**. Each field gets its own slicer.

- Click a button to show only that item.
- **Ctrl**+click, or turn on **Multi-Select** (the check-list icon at the top of the slicer), to choose several.
- Click **Clear Filter** (the funnel with an X) to show all items again.

For a date field, **Insert Timeline** adds a **timeline**, a slider that filters by days, months, quarters or years.

### Formatting and connecting slicers

Select a slicer to see the **Slicer** tab:

| Command | Use it to |
|---|---|
| **Slicer Caption** | Change the title at the top of the slicer |
| **Slicer Settings** | Change the caption, sort order and how items with no data appear |
| **Report Connections** | Choose which PivotTables the slicer filters. One slicer can control several PivotTables built from the same data. |
| **Slicer Styles** | Apply a color style |
| **Columns**, **Height**, **Width** | Arrange the buttons in several columns and set their size |

::: {.tip}
"Ensure that selecting a region filters both PivotTables" means **Report Connections** with both PivotTables checked. Both must use the same source data.
:::

## PivotCharts

A **PivotChart** is a chart linked to a PivotTable. When you rearrange, filter or refresh the PivotTable, the chart changes too, and the other way around.

### Creating a PivotChart

- **From an existing PivotTable**: click in it and choose **PivotTable Analyze › PivotChart**. Choose a chart type and click **OK**.
- **From the data**: click in the source data and choose **Insert › PivotChart**. Excel creates a PivotTable and a PivotChart together.

The PivotTable's Rows become the chart's categories (axis), its Columns become the series (legend), and its Values are plotted. With a PivotChart selected, the field list shows **Axis (Categories)** and **Legend (Series)** instead of Rows and Columns.

### Changing PivotChart options

A PivotChart has the same **Design** and **Format** tabs as any chart (chapter 6), so you can change its type, layout, style, colors, titles and alt text the usual way. The **PivotChart Analyze** tab adds:

- **Field Buttons**: the gray buttons on the chart that let readers filter and sort. Use the arrow under **Field Buttons** to hide some or all of them (**Hide All**).
- **Insert Slicer** and **Insert Timeline**, which filter the chart and its PivotTable.
- **Refresh** and **Change Data Source**.
- **Move Chart**, to put the chart on its own sheet.

Click a field button's arrow to sort or filter right on the chart. The PivotTable filters too.

### Applying styles

Select the PivotChart and choose a style from **Design › Chart Styles**, a color set from **Change Colors**, or a layout from **Quick Layout**, the same as for any chart. A PivotChart can be any standard chart type, but not the special types from chapter 13, such as histogram or waterfall.

### Drilling down into details

When a PivotChart has more than one field on its axis, such as *Category* and then *Product*, you can show more or less detail:

- **Expand or collapse a field.** Click the **+** (Expand Entire Field) or **–** (Collapse Entire Field) button at the lower right of the chart, or right-click an axis label and choose **Expand/Collapse**. Collapsing shows only categories, and expanding shows each product within its category.
- **Expand one item.** Right-click a category label and choose **Expand/Collapse › Expand**, or **Expand to** a particular field.
- **See the underlying records.** In the PivotTable, **double-click** a value (or right-click it and choose **Show Details**). Excel creates a new worksheet listing every source row that makes up that number.

::: {.tip}
"Display the products within each category on the chart" means expanding the field. "Show the records that make up the West region's Q2 total" means double-clicking that value in the PivotTable to show its details on a new sheet.
:::

## Practice

::: {.simmy-placeholder #ch14-practice covers="MO-211 Manage advanced charts and tables: Create and modify PivotTables (create; field selections and options; slicers; grouping; calculated fields; value field settings); Create and modify PivotCharts (create; manipulate options; apply styles; drill down)"}
**Simmy assessment goes here.** Exam-style tasks on creating PivotTables, arranging fields, layout and totals, value field settings, grouping, calculated fields, slicers and PivotCharts. When a student misses a task, Simmy builds the AI prompt (the task as worded, what the student did, and the correct result).

**Starting data.** A workbook named *Trailhead Gear Sales* with one sheet, *Orders*, holding a table named *Orders* (A1:H241): 240 orders from January 2026 through December 2027. Columns: OrderID, Date, Region (North, South, East, West), Channel (Online, Store), Category (Camping, Climbing, Paddling, Apparel), Product (3 per category), Units, Revenue. A sample:

| OrderID | Date | Region | Channel | Category | Product | Units | Revenue |
|---|---|---|---|---|---|---|---|
| T-0001 | 1/4/2026 | West | Online | Camping | Two-person tent | 3 | 597 |
| T-0002 | 1/5/2026 | North | Store | Apparel | Rain shell | 5 | 450 |
| T-0003 | 1/7/2026 | East | Online | Paddling | Touring kayak | 1 | 1,149 |
| T-0004 | 1/9/2026 | South | Store | Climbing | Harness | 4 | 316 |
| … | | | | | | | |

Simmy should generate the full 240 rows with a fixed seed so that expected totals can be checked.

**Tasks.**

1. **Create a PivotTable on a new worksheet named *Summary* that shows total revenue for each category, with the categories down the side and the regions across the top.**
   *Expected result:* PivotTable on sheet Summary; Rows Category; Columns Region; Values Sum of Revenue.
   *Objective:* Create PivotTables.
2. **Add the products under each category, and show subtotals at the top of each group.**
   *Expected result:* Rows Category then Product; Subtotals at top of group.
   *Objective:* Modify field selections and options.
3. **Change the revenue values to show each region's share of its column total, display them as percentages with one decimal place, and name the field *Share of Region*.**
   *Expected result:* Value Field Settings: Show Values As % of Column Total; number format 0.0%; custom name "Share of Region".
   *Objective:* Configure value field settings.
4. **Add a field named *Avg Price* that divides revenue by units, and add it to the PivotTable.**
   *Expected result:* calculated field Avg Price `=Revenue/Units` in Values.
   *Objective:* Add calculated fields.
5. **Create a second PivotTable on a new worksheet that shows total units by quarter and year, with the dates down the side.**
   *Expected result:* Rows Date grouped by Years and Quarters; Values Sum of Units.
   *Objective:* Group PivotTable data; Create PivotTables.
6. **Insert a slicer for the *Channel* field that filters both PivotTables. Display its buttons in two columns.**
   *Expected result:* Channel slicer with Report Connections to both PivotTables; Columns = 2.
   *Objective:* Create slicers.
7. **Create a clustered column PivotChart from the first PivotTable. Apply the *Style 5* chart style and hide all field buttons on the chart.**
   *Expected result:* PivotChart (clustered column) linked to the Summary PivotTable; chart style 5; all field buttons hidden.
   *Objective:* Create PivotCharts; Apply styles to PivotCharts; Manipulate options in existing PivotCharts.
8. **Change the PivotChart so it shows only categories, without the products.**
   *Expected result:* Product field collapsed on the PivotChart (Collapse Entire Field).
   *Objective:* Drill down into PivotChart details.
9. **Display the individual orders that make up the West region's total for the Paddling category on a new worksheet.**
   *Expected result:* a new sheet with the detail records from Show Details on the Paddling/West value.
   *Objective:* Drill down into PivotChart details.
:::
