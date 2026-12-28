# Analyze a workbook

Open the workbook name menu and choose **Example gallery**. Save your current work before switching examples. The walkthroughs below use **Automatic** calculation. Select it in **Data → Calculation options…** if results appear stale.

| Question | Starting point | Result to check |
|---|---|---|
| Which branch sold the most tack? | [Grandstand](../examples/Grandstand.khartoum) | Phoenix, $4,220 |
| How many riders cover the clinic costs? | [Gatehouse](../examples/Gatehouse.khartoum) | 84 at $48 each |
| What mix of tickets fits the resource limits? | [Steeplechase](../examples/Steeplechase.khartoum) | 145 Lawn, 110 Rail, 35 Club |
| How many bookings should we expect? | [Paddock](../examples/Paddock.khartoum) | [Fit and test a forecast](forecasting.md) |
| Which factors explain the variation? | [Paste eight observations](#fit-a-regression) | R² ≈ 0.9790 |

## Follow a total back to its orders

1. In **Grandstand**, leave `B2` set to **All**. Total revenue in `B3` is $18,068. Double-click `C19` in the PivotTable. The **Details** sheet contains the 30 Austin orders. Undo to return.
2. Select **Tack** from the dropdown in `B2`. The dashboard reads $4,084 for Austin, $3,044 for Denver and $4,220 for Phoenix. The three branches sum to $11,348. Click `B3` to inspect the `GETPIVOTDATA` formula.
3. Select a PivotTable cell and choose **Data → Edit pivot table…** to see its source and fields. In your own file, check the source range after appending data and choose **Refresh pivot table**. A details sheet records the rows at the time you opened it.

For a formula-based alternative, open [Tack Room](../examples/Tack-Room.khartoum). Select `A9` for `GROUPBY` or `A18` for `PIVOTBY`. Each formula returns a rectangular set of results. Edit the upper-left formula and leave room for the results to grow. Use **Data → Live summary…** to set up another one.

## Lay out a box office report

Paste this block at `A1` on a blank sheet. Select `A1:E7` and choose **Data → Pivot table…**.

```text
Region	Venue	Level	Tickets	Amount
East	Opera	Floor	10	100
East	Opera	Box	4	80
East	Loft	Box	3	45
West	Apollo	Floor	7	70
West	Apollo	Box	5	100
West	Regal	A*	4	56
```

1. Use **Region** as the first row field. Choose **Add row field** twice to add **Venue** and **Level**. Select **Amount** and **Sum** for the value.
2. Open the layout settings, choose **Compact**, then **Preview**. Region, venue and level share one column. With subtotals at the top you should see East 225, West 226 and a grand total of 451. Choose **Create**.
3. Select the report and choose **Data → Edit pivot table…**. Try **Outline** to put each field in its own column with subtotals above the items. For a list you can copy, choose **Tabular**, repeat item labels and switch off subtotals. Preview each choice before refreshing.
4. On the source sheet, change `E3` from 80 to 90. Check that East now shows 235 and the grand total is 461. Use **Alt+F5** in the report to include any new groups. Add **Tickets** as a second value to compare the revenue with the 33 tickets sold.

See Microsoft's examples of [report layouts](https://support.microsoft.com/en-us/excel/design-the-layout-and-format-of-a-pivottable) and [repeated labels](https://support.microsoft.com/en-us/excel/repeat-item-labels-in-a-pivottable).

### Rearrange a report beside the sheet

Use the same six ticket sales above. Select `A1:E7` and choose **Data → PivotTable Fields…**. Check **Region**, **Venue** and **Amount**, then **Create PivotTable**. The pane stays open beside the new report. On an existing report, select a cell and use **Fields** on the status bar.

- Drag **Level** to **Filters**. Open **Level · (All) → Report filter…** and choose **Box**. The three box-seat orders total 225 with the original inputs. Undo from the grid to restore all six orders.
- Open the **Sum of Amount** menu in **Values** and choose **Add to Values again**. In the second copy’s **Value Field Settings…**, enter **Share** and choose **% of grand total**. Set the number format to **Percentage · 2 decimals**. East accounts for 49.89% of the original 451. Move **∑ Values** to **Rows** to stack the two measures.
- To make several changes with a single undo step, check **Defer layout update**, rearrange fields and choose **Update**. The reset arrow discards pending changes. Closing the pane or switching sheets also discards a pending layout.
- Press **F6** from the grid to reach the pane. Enter a search term, press **Enter** to focus the first match, then **Space** to check it. Open a field’s menu to move it between areas. **Alt+Up** and **Alt+Down** reorder the focused field. **Delete** removes that occurrence. Unchecking the source field removes all its occurrences.

As in [Excel’s Field List](https://support.microsoft.com/en-us/excel/get-started/use-the-field-list-to-arrange-fields-in-a-pivottable), checked text fields go to Rows, date and time fields to Columns and numbers to Values. The pane uses the first numeric cell’s format for dates. For mixed types, use the menus to choose an area explicitly. This workflow supports eight fields per axis, eight report filters and sixteen values. Creating a report requires at least one value.

## Price the clinic three ways

Open **Gatehouse**. At $48 per ticket and 120 riders, gross sales are $5,760. Subtract $12 per rider and $3,000 in fixed costs for $1,320 net. The three tools below are in **Data → What-if analysis…**.

### Solve for one unknown

Select `B11` and choose **Goal Seek**. Set **Set cell** to `B11`, **To value** to `2400` and **By changing cell** to `B4`. Select **Solve**. The proposed price is $57. **Apply result** writes the price. Check `B11` and undo to recover the starting plan.

Goal Seek needs a single adjustable numeric cell and a formula that depends on it. If there are multiple solutions, try starting near the one you want. Use Solver for constraints such as a price ceiling.

### Compare many pairs of inputs

The range `D4:J11` has prices across the top, rider counts down the left and a net-income formula at the top left. The highlighted intersection `G8` gives $1,320. `I8` gives $3,240 at $64. Select an interior cell and choose **Edit data table**. The **Row input cell** is `B4` because each value across row 4 substitutes for the price. The **Column input cell** is `B5` because each value in column D substitutes for the rider count.

To make your own table, set up the corner formula and trial values first. Select the rectangle including both headers and choose **Data table**. A one-input table can compare multiple formulas. See `D16:J18` for the fee needed to hit the goal and the net income at today's price. The table owns its result cells. Change a heading, input or source formula to update them.

### Compare complete plans

Choose **Scenario Manager**. Set **Result cells** to `B11,B12,B13` and preview **Quiet morning**, **Regular clinic** and **Full weekend**. **Show scenario** writes the selected plan's inputs. **Summary sheet** compares the plans in a separate snapshot. Generate a fresh summary after changing assumptions. A scenario can store 1–32 constant inputs on one sheet.

## Allocate seats with Solver

Open **Steeplechase** and choose **Data → Solver…**. The sheet already has a saved model. The gold cells `B8:D8` start at 100, 60 and 22 extra tickets. The objective `C3` shows $8,124 in additional margin. Existing reservations already consume part of the capacity.

1. Inspect the constraints, then select **Solve**. The preview proposes 145 Lawn, 110 Rail and 35 Club tickets.
2. Select **Create answer report** if you want a separate record of the decision. Choose **Apply solution**. On **Box office**, the crowd reaches 610 and `C3` reaches $13,330. One staff minute is left.
3. Change `G7` to `590`. Solve again. The mix shifts to 113, 128 and 29. The margin becomes $12,872. Reducing the capacity changed the best mix across all three stands.

To build a model, use **Set objective** for a formula, **By changing cells** for the numbers Solver may adjust, and **Add constraint** for each limit. The preview lets you inspect the solution before changing the sheet. Re-solve after editing any assumptions. A saved answer report stays as it was when you accepted it.

| Method | Suitable inputs | Limits |
|---|---|---|
| Simplex LP | Linear objective and constraints. Integer and binary choices use branch and bound. | 200 changing cells and 1,024 individual comparisons |
| Nonlinear · SQP | Continuous, smooth formulas. Start near a feasible solution and check the constraints. | 64 changing cells, 512 comparisons, 1–16 starting points and 1–500 iterations per start |

The nonlinear method uses numerical derivatives. Discrete jumps, rounding, sharp corners, volatile formulas and flat regions can make a solution unreliable. Different starts can produce different local solutions. Solver does not implement Excel's Evolutionary method. Excel's saved nonlinear settings map to Khartoum's SQP method where supported. See Microsoft's [Solver walkthrough](https://support.microsoft.com/en-us/excel/define-and-solve-a-problem-by-using-solver) and the [NEOS guide to SQP](https://neos-guide.org/guide/algorithms/sqp/).

## Fit a regression

Paste this tab-separated block into `A1` on an empty sheet.

```text
Return	Units	Days
39	6	3
74	15	4
49	9	9
21	2	1
44	8	5
27	3	2
51	11	6
32	4	2
```

1. Select `A1:C9`. Choose **Data → Data analysis… → Regression**.
2. Choose **Columns**, check **Labels in first row or column** and select **Return** as the response. Leave **Constant is zero** unchecked and **Residuals** checked. Select **Preview** and **Create report** on a new worksheet.
3. Check `B6` for R² (about 0.9790) and `B18:B20` for the coefficients. The fitted return is approximately `15.6058 + 3.8745 × Units − 0.3927 × Days`. Change the first return from 39 to 40 on the original tab and check the report again.
4. Inspect the residuals before predicting new values. These eight observations are a worked example. A high R² alone says little about performance on new data.

**Data analysis** provides 19 tools. Use descriptive statistics, correlation, covariance, ranks or a histogram to explore data. For comparisons, choose single-factor or two-factor ANOVA, an F-test, paired or two-sample t-tests, or a z-test. The remaining options cover regression, moving averages, exponential smoothing, Fourier analysis, sampling and random numbers.

Reports use ordinary worksheet formulas. Some use hidden columns for a shared calculation such as `LINEST`. Inputs are limited to 64 variables and 500,000 values overall. Individual tools can have smaller limits. Regression accepts up to 16 predictors. Random draws can change on recalculation. Paste values into a separate range to keep a sample fixed.

[Workbook guide](excel.md) · [Excel compatibility and checks](compatibility.md)
