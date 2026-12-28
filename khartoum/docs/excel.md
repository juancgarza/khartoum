# Working with spreadsheets in Khartoum

Open [Khartoum.html](../Khartoum.html) in a modern browser. Click the **workbook name** at the top left for files, history and the **Example gallery**. Press **F1** to search commands, sheet names or addresses. Try **Ctrl+/** for the shortcut list.

For [formulas in another language](formula-language.md), choose **View → Formula language…**. Try the ticket order with decimal commas. The examples below use English formulas with decimal points and comma lists.

## Six ways to start

| Time | Try this | What to look for |
|---|---|---|
| 30 seconds | Open **Box Office** in the gallery. Use the guest controls to go from four to six. | The group discount kicks in. The total moves from $314 to $421.20. **Prices** compares stands. Printing **Ticket** produces a single receipt. |
| 1 minute | Open **Projector**. Raise `G5` from `100` to `250`. | [Compare the two payment plans](#compare-two-payment-plans) and check the payoff date. |
| 1 minute | Open **Matinee** and set `B5` to `4`. Choose **Data → Refresh All**. | Watch group bookings fill a [seven-day calendar](#refresh-the-box-office-report) that includes Wednesday with no orders. |
| 2 minutes | Open **Continuity**. Select `D9:G20` and choose **Review → Check formula patterns…**. | [Find a missing sale](#check-formula-patterns), a fixed total and an incorrect fee. |
| 2 minutes | Open [Playbill.khartoum](../examples/Playbill.khartoum) through **Open workbook…**. | Make one edit across January, February and March. Check a three-sheet sum and try two different print layouts. |
| 5 minutes | Open **Steeplechase**, then **Data → Solver…**. | Allocate tickets under capacity, staffing and other limits. See the [analysis walkthroughs](analysis.md) for the solution, a PivotTable, Goal Seek and regression. |

## Compare two payment plans

Open **Example gallery → Projector** or download the [Khartoum workbook](../examples/Projector.khartoum) or [Excel workbook](../examples/Projector.xlsx). A fictional cinema is replacing its projector. It finances $27,000 for five years at a fixed annual rate of 7.5%.

1. On **Plan**, the gold cells are inputs. The $541.02 scheduled monthly payment comes from `=-PMT(D5/12,E5,B8)`. With $100 extra per month, the last payment falls on March 31, 2031.
2. Change `G5` to `250`. The last payment moves to April 30, 2030. Interest saved compared with the original loan rises from $1,029.57 to $1,997.35. The model uses full precision and displays cents.
3. Click **01 Payments**. Try a one-time payment in column G. Column F shows how much extra the plan actually uses, capped at the remaining debt. Any entries dated after payoff have no effect. The first payment falls one month after the start date. [EDATE](https://support.microsoft.com/en-us/excel/functions/edate-function) counts from that original date for each payment.
4. **Baseline** keeps the original schedule for comparison. [IPMT](https://support.microsoft.com/en-us/excel/functions/ipmt-function) and [PPMT](https://support.microsoft.com/en-us/excel/functions/ppmt-function) split interest and principal. `J18:J21` compare totals, including a zero-interest case. **TOTALS MATCH** checks that the sums reconcile within a cent.
5. **Equipment** uses [SLN](https://support.microsoft.com/en-us/excel/functions/sln-function) for straight-line depreciation. Change the useful life or residual percentage to see how book value at payoff changes. The loan terms stay the same.

For your own example, choose **Data → What-if analysis… → Loan planner** or press **F1** and search for **loan planner**. Enter the annual rate as `7.5` for 7.5%. In the finished worksheet enter `7.5%` in `D5`. The preview estimates the number of payments with [NPER](https://support.microsoft.com/en-us/excel/functions/nper-function). The sheets calculate each monthly payment, including a smaller final installment if needed. Choose **Add four sheets** or **New workbook**. One undo restores the prior workbook. New sheets and defined names get unique names when a plan already exists.

The model uses a [fixed rate and end-of-period payments](https://support.microsoft.com/en-us/excel/functions/pmt-function) in USD for 1–360 months. It excludes fees, insurance, penalties and tax effects. Actual loan agreements can apply daily interest or round each payment differently.

### Compare scenarios with the agent

Open **Review → Agent workbench…** in Projector. Choose **Compare Plan!G5** to try all four saved scenarios from the same starting point. **Review 250** shows the proposed input and recalculated outputs side by side. With the original $100 payment, moving to $250 moves the payoff date from March 31, 2031 to April 30, 2030 and saves another $967.78. **Apply 1 input** commits it as one undoable change.

For a reusable comparison choose **Add to recipe** before reviewing a change, then **Save recipe**. Or open **Recipes → Open recipe…** and choose the [three-payment comparison](../examples/Projector.khrecipe.json). The [agent guide](agent.md) covers replay, the Matinee ticket example, review files, MCP and local models.

### Print a chart with the worksheet

Choose **Export → Print / PDF…** on **Plan** for a one-page report. **Automatic** places charts at their worksheet positions and lays the two built-in budget charts side by side below their table. Choose **Below worksheet** to keep cells clear. Khartoum saves that layout choice in its own workbook format. **Include charts** toggles the print job. **Edit chart → Print with sheet** changes [one chart’s print setting](https://learn.microsoft.com/en-us/office/vba/api/excel.chartobject.printobject) and round-trips through XLSX.

Saved print areas include charts anchored in visible cells inside the area. An in-place chart that crosses a page break is split at the boundary. **Selection** prints the selected cells without charts. A separate chart sheet prints as a full page.

## One edit across three months

**Playbill** tracks 72 performances at a fictional theater. It comes in [Khartoum](../examples/Playbill.khartoum) and [Excel](../examples/Playbill.xlsx) formats.

1. On **Quarter**, select `A3`. The formula `=SUM(Jan:Mar!A3)` adds the same cell across the tabs from Jan through Mar, in tab order. The starting net receipts are $925,168.64.
2. Click **Jan**. Hold **Shift** and click **Mar**. Check for the **3 sheets** badge. Type `10%` into the yellow `B5` and press **Enter**. All three house shares fall from 12% to 10%.
3. Click **Quarter**. The net rises to $947,095.20. Gross sales stay at $1,096,328. This gives you a quick check that only the fee changed.
4. Open **View → Custom views…**, select **Box office** and choose **Show**. The view hides the financial breakdown and enlarges the ticket ledger. Choose **Quarter** in the same dialog to return. The new amounts remain.
5. Show **Print returns**. The line before row 20 separates the first two productions from the last two. Drag the line or click it and enter a row. **Print / PDF** shows how the change affects the output. Rows 1–7 repeat. **Normal view** returns to the grid.

A group writes to the same addresses on each selected worksheet. Use Ctrl/Cmd-click to toggle individual tabs. **Edit → Fill across worksheets…** can copy contents, formatting or both. Choose **Print / PDF…** while the tabs are grouped to print them together. Click the sheet-count badge to ungroup before making changes that belong on just one tab. A single undo reverses a group edit.

A custom view saves the active sheet, selection, zoom and panes. You can include hidden rows and columns, filters and print settings. Hiding costs is only a display choice. Anyone with the workbook can still read them. For financial data, check what travels with a file before sharing. Excel disables Custom Views in workbooks containing Excel tables. Playbill uses plain ranges so the views can travel.

## Navigate a large workbook

Choose **View → Navigation…** or press **F1** and search for **Navigation pane**. The pane lists worksheets and chart sheets in tab order. Try it in [Projector](../examples/Projector.xlsx). Search for `Loan_Life` and press **Enter** to reach `Equipment!B4`. Find `Loan_Extra` to return to `Plan!G5`. Use **Filter by type** to see just the charts, tables, PivotTables, pictures, shapes, controls, slicers, named ranges or cell ranges.

- **Browse with the keyboard.** Press **F6** to move between the grid, panes and other controls. In search, press **Down** to enter the results. Use **Up** and **Down** to browse, **Right** to expand a sheet and **Left** to return to the sheet or collapse it. **Home** and **End** reach the first and last visible entries. **Enter** selects the item on the correct sheet. **Escape** clears filters, then closes the pane.
- **Manage objects.** Right-click, choose **…** or press **Shift+F10**. Use **F2** to rename a chart, picture or PivotTable. Chart titles and image descriptions stay intact. Renaming a PivotTable updates linked charts and slicers. You can show or hide floating pictures, charts and shapes. **Delete** asks for confirmation before removing a chart or floating picture. Use undo to restore a change.
- **Open it from the status bar.** Choose **View → Status bar…**, enable **Sheet number**, and apply. Click the new sheet count and choose a visible tab. The count omits hidden sheets.
- **Find ranges.** Search uses the worksheet's existing cell locations, including spill results. Contiguous blocks follow the same region rules as **Ctrl+A**. Sheets above 150,000 occupied cells or 256 separate regions can show one combined cell range. Large lists expand in groups of 100. Fixed names and unions on one sheet can be selected. For calculated names, constants or broken references, use Name Manager.
- **Respect visibility.** A hidden sheet offers **Unhide** before showing its contents. Sheets marked `veryHidden` stay out of the list. Workbook and worksheet protection still apply. Hidden items are not a way to secure private data.

See [Microsoft’s Navigation pane guide](https://support.microsoft.com/en-us/excel/use-the-navigation-pane-in-excel) for the corresponding Excel commands.

## See how worksheets are connected

Open [Playbill](../examples/Playbill.xlsx) and choose **Audit → Worksheet relationships…**. January, February and March supply the Quarter sheet. This is Khartoum’s take on Excel’s [worksheet diagram](https://support.microsoft.com/en-us/excel/see-links-between-worksheets-in-excel-for-windows) and [cell relationship view](https://support.microsoft.com/en-us/excel/see-links-between-cells-in-excel-for-windows).

1. Choose the arrow from **Feb** to **Quarter** or select that row under **Formulas by link**. Each arrow points to the worksheet using the input. Select `Feb!A3` to see the source, or `Quarter!A3` to visit the formula.
2. Choose **Quarter** in **Focus sheet**. Try **Inputs** and **Dependents**, then **Reset**. Drag a card to rearrange it. For a large workbook, use the sheet selector and limit the levels. The diagram draws up to 16 sheets and 36 links. The list covers the whole selection.
3. Choose **Excel report** for a separate workbook with filterable tables of links, visible sheet counts and example addresses. **Save recipe** records the map settings for [another run](agent.md#which-sheets-feed-the-report). Neither action edits the source.

Why are there 40 distinct linked formulas but 20 on each of three links? Some formulas read all three months. A link counts each consuming formula once. A single formula may also read more than one range. In Projector the ⇄ marker identifies worksheets that refer back to each other. Different cells on each sheet can participate in those links without any circular calculation.

The map follows accessible formula references in one workbook, including recognized literal references in inactive branches. It excludes same-sheet reads, chart series, external files and refresh connections. A name or dynamic reference can have a different target after recalculation. Hidden or protected areas can omit links. [Scope and limits](agent.md#scope-and-limits) covers the analysis and export caps.

## Trace errors across sheets

Open [Intermission](../examples/Intermission.xlsx), select `Statement!E5` and choose **Review → Trace issues…**. Leave **All visible sheets** selected. **Allow formula access and trace** groups 13 errors into two patterns. **Trace Statement!E5** shows how four conversions feed the nightly receipt. [Test a correction and a known total](agent.md#trace-issues). See Excel’s guides to [formula relationships](https://support.microsoft.com/en-us/excel/display-the-relationships-between-formulas-and-cells) and [detecting formula errors](https://support.microsoft.com/en-us/excel/detect-formula-errors-in-excel).

For imported workbooks, choose **Excel compatibility… → Trace saved differences…** to find formulas that disagree with their saved answers. A number can change without producing an error. Two common things to check are the date settings and the availability of source workbooks.

- For [two-digit years](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365-apps/excel/two-digit-year-numbers), the default cutoff puts 00 through 29 in the 2000s and 30 through 99 in the 1900s. In month-first mode `12/99` is December 1, 1999. A named month followed by `0` can mean that month in 2000. Use a four-digit year to make the intent clear.
- [Certain criteria functions](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365-apps/excel/formula-returns-value-error) can return `#VALUE!` with a closed source workbook. Khartoum recognizes direct closed references in `SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTIFS` and `COUNTBLANK`. Other unsupported external reads can still return `#REF!`. Tracing never opens or downloads another file. You can [test saved link values on a copy](agent.md#reconnect-missing-workbooks-from-saved-inputs).

## Show changes in a cell or range

Click the workbook name and choose **Save a version…** before editing. Select a cell or range, choose **Review → Show changes…** and click **Compare versions**. You can inspect up to ten intervals at a time. For a numeric result, click a point on the chart to find its interval. **Explain interval…** follows the formula at that point in the history. **Compare with current…** checks that earlier copy against the open workbook.

The [history walkthrough](agent.md#when-did-the-result-change) shows five changes to one amount that ends where it started. The timeline uses saved snapshots on this device. It cannot identify the author or detect edits that cancel out between snapshots.

## Compare two versions of a report

Open [Encore](../examples/Encore.xlsx) and select `Settlement!A5:E8`. Choose **Review → Compare a range…**. Use [the earlier settlement](../examples/Encore-Earlier.xlsx) as the baseline and allow the range comparison. Six positions show new answers. Choose **No formula edits** and compare again. All 20 pass because the changed inputs are on a different sheet.

Select `E5` in the results. **Explain E5** asks to follow formulas into Inputs. [See why the theater kept $120 less](agent.md#why-did-the-theater-keep-less). Choose **Reach a target**, set **At least** to `1200` and [check the proposed ticket price](agent.md#reach-a-target) before applying. For a new agreement, repeat with [Encore-Minimum](../examples/Encore-Minimum.xlsx). This time the range shows a formula edit in `C5`.

Compare a range by address when the layout stayed fixed. For a ledger that someone sorted, use [Compare records](agent.md#compare-records-after-a-sort) with a stable key. If the original report depended on `TODAY()` or `NOW()`, [test its reporting time](agent.md#check-the-original-reporting-time) first.

## Compare distant cells in one sheet

1. Open **Weekend**, select `G6` and choose **View → Split**. The four panes show different parts of the same worksheet. Scroll down in the bottom pair or sideways in the right pair while keeping the headings and the other totals in view.
2. In the lower left, change `B6` from 120 to 130. In the upper right, **Tickets sold** changes from 2,540 to 2,560. Undo it. You can also start a formula, click a reference in another pane and press **Enter**.
3. Drag a divider to move it. With the divider focused, use the arrow keys or **Shift** with an arrow for a smaller step. Double-click it or press **Delete** to remove just that divider. Use **View → Remove split** to return to the full sheet.
4. For two panes, select `A6` to split above row 6 or `G1` to split before column G. Selecting a row or column heading works too. At `A1` the command divides the window in the middle.

Click a cell to work in its pane. **F6** and **Shift+F6** move between panes and workbook controls. To interact with an object such as a chart or a checkbox, activate its pane first. **Freeze** keeps headings fixed and replaces the split. Workbook copies, Excel files and custom views remember splits. Each pane fits the available screen space. Reopening restores scroll positions to cell boundaries.

[Excel split panes](https://support.microsoft.com/en-gb/excel/split-panes-to-lock-rows-or-columns-in-separate-worksheet-areas) · [Excel keyboard shortcuts](https://support.microsoft.com/en-us/accessibility/excel/keyboard-shortcuts-in-excel)

## Reuse formatting with cell styles

1. In **Weekend**, select `B2:B7`. Choose **Format → Cell styles…**, click **Good** and inspect the sample. Choose **Apply**. The numbers keep their original formats.
2. Select `B2` and open the gallery again. Choose **New style…**, name it `Tickets` and choose a fill. Under **Style includes**, leave **Font** and **Fill** checked and clear the other four boxes. Choose **Save style**, then **Apply** in the gallery. Apply **Tickets** to `C2:C7` too.
3. Reopen **Tickets** and choose **Modify…**. Change the fill and save. All cells linked to the style pick up that change, including cells on other sheets. If you applied a different fill directly to a cell, it keeps that override. **Duplicate…** lets you vary a style without changing the original.

The six groups are **Number**, **Alignment**, **Font**, **Border**, **Fill** and **Protection**. Choose only the groups the style should control. Apply **Normal** to reset those groups to the workbook defaults. **Delete** removes a style from its linked cells and keeps their direct formatting. Normal cannot be deleted. A change that would affect protected formatting can be blocked.

Use **Merge styles…** to copy definitions from another `.xlsx` or `.khartoum` file. Review the names and enable **Replace styles with matching names** only if you want to update existing definitions here. The merge skips Normal and leaves the source data behind. Excel files carry named cell styles, linked cells, row and column styles and the sheet’s default dimensions. Theme colors may resolve to fixed colors, and a missing font can change the fit.

See Microsoft’s guides to [cell styles](https://support.microsoft.com/en-us/excel/apply-create-or-remove-a-cell-style) and [copying styles between workbooks](https://support.microsoft.com/en-us/excel/copy-cell-styles-from-another-workbook).

## Display the same amount two ways

Enter `31.2345`, `-2.005`, `0` and `West` in `B2:B5`. Select them and press **Ctrl+1**. On **Number**, paste this in **Format code** and check the sample.

```text
[Blue]0.00;[Red](0.00);[Color10]"None";[Magenta]"ID-"@
```

The sections control positive numbers, negative numbers, zero and text. You'll see a blue `31.23`, a red `(2.01)`, `None` and `ID-West`. The formula bar still has `31.2345`. Try `=B2*10000` in another cell. It returns `312345`. The same format code in `TEXT` returns a string. Blood renders the number and text sections. The worksheet uses the workbook's indexed palette for `[Color10]` and preserves that palette in Excel files.

An empty section hides its result. For instance, `;;;` leaves the grid cell empty to the eye. A person or program with access to the file can still read its contents. For private information use a redacted copy. See Microsoft’s [custom number format guide](https://support.microsoft.com/en-us/excel/review-guidelines-for-customizing-a-number-format).

## Precision as displayed

By default calculations use the full stored number. For a single result, use `ROUND`. To see what happens when the whole workbook rounds at each cell, open [Penny](../examples/Penny.xlsx). Choose **Data → Calculation options… → Set precision as displayed → Preview changes**. You can also open **Khartoum-Precision.html** in the agent ZIP to start at the comparison.

Each ticket carries a fee of $0.825. The three fees add to $2.475 and `Tickets!D5` rounds that to $2.48. With the setting on, each fee becomes $0.83 before the sum. D5 becomes $2.49, matching the receipt. **Cancel** leaves the workbook alone. Try **Apply** and **Ctrl+Z** to see both answers on the sheet.

- The preview recalculates both versions at the same instant using the other options in the dialog. It lists up to eight examples and reports new and cleared errors. It compares accessible cells visible in both runs. The setting itself includes hidden sheets and cells.
- Blood rounds each numeric entry or formula result once as it reaches its cell. Each cell in a spill uses its own number format. A cell overrides a row, a row overrides a column and a column overrides the Normal style. Changing a format can now change dependent formulas. Intermediate arithmetic within one formula retains full precision.
- Supported formats include fixed decimal places, currencies, percentages, scientific notation, scaling commas, fractions and numeric sections selected by sign or condition. General, date and time masks, text, hidden sections and unrecognized formats keep the original number. Conditional formatting and column width do not set calculation precision.
- Excel imports with `fullPrecision="0"` or `"false"` enable the setting. Khartoum keeps the entered numbers in `.khartoum` files, so turning it off restores any digits still available. **Save that backup before exporting to Excel.** Live Excel exports carry the setting and write rounded inputs. Values-only files store the calculated values. [Microsoft explains the permanent loss of digits in Excel](https://support.microsoft.com/en-us/excel/set-rounding-precision). Opening a previous export cannot recover missing digits.
- A proposal that would overwrite a more precise number or round a requested input is blocked. The local agent's `overview` shows `precisionAsDisplayed: true` when active. [Check rounding](agent.md#find-the-extra-cent) compares specific charges without changing the workbook setting.

## Check workbook size and unused formatting

Press **Ctrl+Shift+G** or open **Review → Workbook statistics…** to compare the current sheet with the entire workbook. The workbook includes hidden tabs. Each formula counts once in **Cells with data**. Spill results have a separate count. **Copy counts** puts a tab-separated table on the clipboard.

Click **Last cell**’s address or press **Ctrl+End** in the grid. A blank cell with a stored format can put the end far past your data. If it does, use **Review → Check performance…**.

1. Inspect a sample address to jump to the first candidate on a sheet. Reopen the check to make changes. A fill, border or blank input area may be intentional.
2. Select the sheets you want to clean. The check looks for individually formatted blank cells beyond content, tables and reserved ranges. It skips hidden or protected sheets, hidden rows and columns, whole-row and whole-column formats, checkboxes and explicit protection settings.
3. Optionally remove unused custom styles. This checks links across the entire workbook, including hidden tabs. Built-in and hidden definitions stay in place.
4. Review the counts and confirm. **Ctrl+Z** restores the change in one step. Save a copy and check it before replacing a file.

See Microsoft’s [workbook statistics](https://support.microsoft.com/en-gb/excel/check-workbook-statistics) and [cell cleanup](https://support.microsoft.com/en-us/excel/cleanup-cells-in-your-workbook) guides.

## Edit, clean and summarize data

- **Find specific cells.** Enter `Jan!B5` in the address box. Use **Ctrl+G** to jump or **Go To Special** to select formulas, blanks or other cell types. Ctrl-click selects separate areas. Use **Alt + semicolon** for visible cells in a filtered range.
- **Enter a repeated formula.** Select a range, type a formula and press **Ctrl+Enter**. Use **Ctrl+D** to fill down or **Ctrl+R** to fill right. **F4** cycles reference locks while editing. **Ctrl+Alt+V** opens Paste Special.
- **Make a table.** Select a block including headers and press **Ctrl+T**. Select a table cell to reach **Data → Calculated column…**, **Show totals row**, **Row cards…** and **Table settings…**. Tab out of the last data cell to append a row.
- **Clean text.** Put an example in the next column, then try **Ctrl+E** for Flash Fill. Check the preview against several cases. The result is a set of values. For a repeatable cleanup, use **Get & Transform**.
- **Collect input.** Use **Data → Data validation…** for lists and numeric limits. Inspect [Box Office](../examples/Box-Office.xlsx) for checkboxes, option buttons, a spinner, a dropdown, a slider and a chart sheet that react to choices.
- **Watch a trend.** Open **Silks** in the gallery. Choose **Trail** in `A3`, then raise the target in `B3` to 90. Follow the eight sessions in each sparkline and check `E3` for the number of horses meeting the new target.

### Edit one record at a time

Open **Matinee** from the gallery. Type `Orders!C3` in the address box and choose **Data → Data form…**.

1. On receipt `VS-1002`, change **Seats** from `2` to `5`. **Gross** previews $120. The worksheet still holds $48. Click **Restore** to cancel, or press **Enter** to save.
2. Close the form. Go to `Matinee!B5` and use **Data → Refresh All**. After saving five seats, the week shows 98 tickets and $2,430.
3. Reopen the form in **Orders**. Select **Criteria**, type `Gallery` under **Section** and `>=4` under **Seats**, then choose **Find Next**. Both conditions must match. Use **Page Up** and **Page Down** to review the results. **Clear criteria** returns to all visible records.

Text searches ignore case and match the beginning of a field. Use `=Gallery` for an exact match, `*hall*` to find a word anywhere, `?` for one character or `~?` for a literal question mark. Use `=` to find blank fields. The form searches visible records and leaves worksheet filters in place.

Click any cell in a table or select a plain list including the headings. Each of the [up to 32 fields](https://support.microsoft.com/en-us/excel/add-edit-find-and-delete-rows-by-using-a-data-form) needs a distinct name. **New** appends a record if there is space underneath. Enter adds it and opens the next blank record. A consistent formula down a list fills into the new record. Calculated fields display results. Type formulas in the grid, since formula-like input in the form stays text.

**Delete** asks before moving the remaining records up within the list. Cells below the list and in adjacent columns stay in place. Close the form and use **Undo** to reverse one save, addition or deletion. Protected sheets only permit changes to unlocked inputs. Edit linked and report data at the source.

### Check a column before using it

Open [Matinee](../examples/Matinee.xlsx), click `Orders!C3` and choose **Data → Column profile…**. The whole BoxOffice table is in scope. **Seats** has 22 populated rows, 9 different values and a sum of 95. Choose **Section**. The nine Circle orders are the most frequent. Click that bar to go to the first one in `B3`. **First repeat** goes to the first row whose value was seen earlier.

- For a plain list, select the range. Clear **First row has headings** if the first row contains data. Hidden rows, filtered rows, hidden columns and table totals stay out of the profile. The source line reports exclusions.
- Check **Error** and **Empty** before using a total. Click the jump buttons to inspect the first such cell. A formula returning `""` counts as empty. **Empty strings** identifies how many of the empty cells contained text of length zero.
- **Distinct** counts different populated values. **Unique** counts those occurring exactly once. Both omit blanks and errors. Numbers, text, dates, times and logical values stay separate. Clear **Match case** to group case variants and equivalent Unicode spellings.
- The distribution shows up to eight values, ordered by count and then by first occurrence. Sums, averages and sample standard deviations use ordinary numbers. Dates and times never increase a sales total.
- With more than 1,000 visible rows, the worksheet starts with a sample. Switch to **All visible rows** for the whole range. One calculation can include 50,000 rows and 256 columns, subject to 250,000 cells including headings and the size limits for a query source. The displayed sample shrinks to fit very wide ranges. Narrow the selection if the full option is disabled.
- Choose **Add report sheet** to put the counts, statistics, source, sampling scope and case setting in a new sheet. This is a snapshot. Undo removes the report, and a regular Excel export includes it.

Inside **Get & Transform**, **Column profile…** checks the result of the selected step. Click a value to jump to its first row in that preview, even on another page. The editor starts with all rows of its result. The design follows Microsoft’s [Power Query data profiling tools](https://learn.microsoft.com/en-us/power-query/data-profiling-tools).

### Paste a formatted range from another spreadsheet

1. Copy one table in Excel, Sheets or Calc. Choose the upper-left cell in Khartoum and press **Ctrl+V**. When the source supplies a formatted HTML table, Khartoum reads numeric values, text identifiers such as `00123`, booleans, dates, percentages, common styles and merged headings. The precision in the source matters. A cell displayed as `$1,500.24` can still contain `1500.239451`.
2. Check the totals. For a table carrying formula metadata, Khartoum pastes the results first. Leave the range selected, press **Ctrl+Alt+V** and choose **Review formulas**. Review the addresses, expressions and current values. Select only the formulas you trust and click **Apply selected**. One undo restores the pasted results. A second undo removes the paste.
3. For a different layout, undo the paste and choose **Edit → Paste special…**. Use **Transpose**, or **More options… → All with column widths** when the source supplied widths. **Ctrl+Shift+V** pastes values into the existing formatting. Some browsers provide only plain text with this shortcut. A plain-text paste uses the ordinary worksheet input rules, including formula entry.

**Ctrl+C** within Khartoum keeps live formulas, with relative references adjusted at the destination. Other applications receive plain text and, when the browser permits, a table containing the results. The HTML omits formula sources, link targets, notes and workbook names. It can contain the full underlying value of a formatted cell. To share a working model use **Export → Excel workbook (.xlsx)**.

The reader accepts one HTML table up to 12 MiB of markup and 250,000 cells. Merged cells need an unfiltered rectangular destination. Review supports R1C1 formula metadata such as `=SUM(R[-2]C:R[-1]C)`. It places one block starting at the top left of the current selection. Pictures, linked styles and scripts inside the table are ignored. The source application and browser can omit metadata. Custom formats and rich text can change on the receiving side. For example, Calc’s HTML file importer can display a custom currency mask as General while keeping the numeric value.

### Copy a total from the status bar

In **Weekend**, select `A1:D7`. The bar at the bottom shows an average of about `141.11`, a count of `28` and a sum of `2,540`. Click **Sum** to copy `2540`. Select an empty cell and paste. On a small screen use the sliders next to the sheet tabs. If browser clipboard access is blocked, use **Edit → Paste** in Khartoum.

Right-click the status bar or use **View → Status bar…**. Choose **Numerical count**, **Min** and **Max** and click **Apply**. The ticket counts range from `75` to `275` across `18` numbers. The remaining ten cells contain labels. This preference stays in the browser. Hidden rows and columns are skipped, overlapping selections count once and a number format that hides a value still leaves it in the calculation. Click any result to copy the underlying number.

## Add a calculated column to a table

Choose **Data → Add calculated column…** for a new field. Pick an operation and operands, inspect the generated formula and page through its results. The [Matinee example](agent.md#what-would-we-keep-after-a-20-fee) includes a proposed column and six independent checks. Use **Data → Calculated column…** to edit a column directly with your own formula.

Khartoum stores the formula in the table so it fills new rows. This follows Excel’s [calculated column](https://support.microsoft.com/en-us/excel/use-calculated-columns-in-an-excel-table) and [structured reference](https://support.microsoft.com/en-us/excel/using-structured-references-with-excel-tables) conventions. In an exported XLSX the individual worksheet formulas include the table name to support readers that require an explicit source. The table definition retains its short template.

## Ask a follow-up about one sale

In **Matinee**, select `Orders!E3` and choose **Review → Ask Khartoum…**. Ask `What is Gross for Receipt VS-1002?`, then `What if Seats were 5?`. The receipt stays selected through both questions. [Run a check on the proposed $120](agent.md#ask-khartoum) before you approve the edit. An installed model is optional.

## Ask about a table with Analyze Data

Open **Matinee**, select `Orders!C3` and choose **Data → Analyze data…**. You can also select a rectangle with a header row and records. Click a suggested question, use the field controls or type a question and press **Enter**.

| Try this | What to check |
|---|---|
| `Which Section had the highest Gross?` | Stalls earned $1,050 of $2,358. Click its bar to inspect all seven source rows. |
| `¿Qué Section vendió más Seats?` | Circle sold 38 of the 95 tickets. |
| `Top 2 Section by Gross` | The first page shows Stalls and Circle. **Next** shows Gallery. The headline still covers all 22 orders. |
| `Gross by Section where Seats = 3` | Four matching orders produced $252. |
| `Average Price by Section` | $24.27 overall. The engine averages all 22 records, so each sale has the same weight. |
| `Gross by Date` | The line follows six dates with orders. Absent dates stay absent. |

**Insert PivotTable** adds a worksheet and chart in one undo step. For `Gross by Section` the worksheet uses `SUMIFS` with structured table references. Change `Orders!C3` from 2 to 5 and Circle rises from $912 to $984. Refresh the PivotTable after groups or rank order change. **Insert snapshot** copies just the displayed page to a new sheet and records the overall total and matching row count below it. **Save recipe** lets you [repeat a question](agent.md#which-section-earned-the-most) against a new copy.

### What counts as a pattern?

- A ranking uses every group and gives equal values the same rank. A share appears only for sums of nonnegative inputs and row counts with a positive total. A single group must contribute more than half to count as a majority.
- A steady rise or fall needs at least four observed dates or periods in order. Every group value must move in the same direction.
- With eight or more numeric groups, the engine calculates `QUARTILE.INC` at 1 and 3. A flagged group sits more than 1.5 interquartile ranges below the first quartile or above the third. Select the explanation to see the quartiles. A flag is a reason to inspect the rows.

The pane follows the workflow of [Analyze Data in Excel](https://support.microsoft.com/en-us/excel/analyze-data-in-excel). Khartoum uses local question patterns with exact headings, including `[Sold by]` for names containing **by**. It supports one grouping, one equality filter and daily, monthly, quarterly or yearly buckets. Non-numeric values and errors in a requested measure need attention. Blank values are skipped. Hidden and filtered rows stay out of the calculation. Use a snapshot for filtered or partially displayed results, calendar buckets, medians and counts. The pane requires all visible records to fit within 50,000 rows, 250,000 cells and 32 MiB.

## Quick Analysis in one minute

Open **Example gallery → Weekend**, or paste this tab-separated ledger into `A1` on a blank worksheet. The Saturday figure for Loft adds 15 to Friday’s tickets.

```text
Venue	Friday	Saturday	Sunday
Opera	180	245	150
Regal	160	275	130
Bijou	105	135	120
Opera	125	150	115
Loft	120	=B6+15	105
Regal	100	115	75
```

1. Select `A1:D7`. Click **Quick Analysis** beside the selection statistics or press **Ctrl+Q**. You can also use **Data → Quick Analysis…** from a single cell to use the surrounding data.
2. Keep **Headers** and **Row labels** selected. **Formatting → Data bars** compares the 18 counts. **Charts → Line** plots the three days. Switching tools only changes the preview.
3. Choose **Totals → Sum**. Check the formulas and totals for Friday (790), Saturday (1,055) and Sunday (695). Click **Insert totals** to write them in `B8:D8`. Change `B6` from 120 to 130. Friday and Saturday each rise by 10. One undo restores the input and another removes the totals.
4. Select `A1:D7` again. Try **Tables → PivotTable**, choose **Venue** for Rows and **Saturday** for Values, then click **Create PivotTable**. On the new sheet Opera has 395 tickets and Regal has 390. The grand total is 1,055.

**Totals** and **Sparklines** offer two output directions. Keep the destination clear or choose another direction. For filtered lists, **Visible rows only** uses `SUBTOTAL` formulas. **Count** counts nonempty cells. **% of total** uses the sum of the entire data block. A running total grows from the upper left of the data block through the current row or column. Preview up to six results at a time. The full output is checked before writing.

## Total rows and columns together

The [Weekend workbook](../examples/Weekend.xlsx) has space for totals. Opening **Weekend** from the gallery selects the block for you. Select `B2:E8`, including the empty column on the right and the empty row at the bottom. Press **Alt+=**. The rows and columns get their own formulas and `E8` shows **2,540** tickets. One undo removes all ten formulas.

Select just `B8` and press **Alt+=** again. Khartoum proposes `=SUM(B2:B7)`. Drag over a different range to replace the highlighted reference, press **Enter** to keep it or **Esc** to cancel. The **Σ** menu also offers AVERAGE, COUNT, MIN, MAX and a single sum of a selected rectangle. Filtered columns and full table fields use `SUBTOTAL`.

## Automate the Weekend ledger

Open a fresh **Weekend** example. Click **Macros**. Review **Total weekend tickets** and choose **Preview**. You can also read [ticket-sales.khm](../ticket-sales.khm) directly. The preview lists a new table called `Sales` and ten changed cells. **Apply preview** creates an editable table. Changing `B6` to 130 raises the grand total in `E8` to 2,560. One undo reverses that edit. A second undo removes the table and its formulas together.

`TABLE Sales A1:E8 TOTALS` uses the existing last row for totals. Without `TOTALS` the last row is an ordinary data row. Set unique, nonempty text headings first. Include at least one data row. The command keeps the existing rectangle in place and counts its cells against the macro write limit. `FILL` follows relative cell references and leaves field names like `[Q1]` alone.

The Linux build runs the same script on [ticket-sales.tsv](../ticket-sales.tsv). From the `khartoum` directory, try the following commands.

```sh
./khartoum ticket-sales.tsv --macro ticket-sales.khm --eval 'SUM(Sales[Total])'
./khartoum ticket-sales.tsv --macro ticket-sales.khm --get E8 B6=130
```

The first command prints `2540` and the second prints `2560`. CSV and TSV hold cell contents only. Run the macro again on the source file to rebuild the table definition. In the browser, a Khartoum workbook or an Excel workbook keeps the table.

## Build a formula one argument at a time

1. Open **Matinee**. In `A21` press **Shift+F3** or click **ƒx** beside the formula bar. Find `SUM` and press **Enter**.
2. Choose the grid button beside **number1**, select **Daily** and drag from `E2` through `E8`. You can also type `E2:E8` in the address field. Choose **Use range**.
3. Check the preview. It shows $2,358 in sales as the number `2358`. Choose **Apply formula**. Change `B5` to `4` and use **Data → Refresh All**. Your new total is `1878`.
4. Select `A21` and press **Shift+F3** to edit the saved formula. **Cancel** leaves the cell untouched. **Edit in formula bar** lets you continue typing before you commit.

To build a nested call, focus a field and choose **Insert function…**, or press **Shift+F3** there. For instance, place `SUM(B2:B4)` inside the **number** field of `ROUND`. Set **num_digits** to `2`. A preview beside each field shows what that expression returns. The result panel shows the selected function, including a small grid for an array. It cannot predict every spill collision, filter change or manual recalculation. Very large expressions can exceed the preview limit.

- Inside a formula, type `=XLOOKUP` and press **Ctrl+A** immediately after the name to open Function Arguments. Use **Ctrl+Shift+A** there to insert argument names as editable placeholders. Press **F4** on a reference to cycle through absolute and relative addresses.
- Use **Add argument** for another input, or another pair of inputs in `SUMIFS` or `LET`. Use commas inside a field only as part of an expression, array, range group or quoted text. Enter text constants in double quotes. Inside a field, use **Alt+Enter** for a line break and **Enter** to apply.
- Start typing a workbook name, table or function and press **Tab** to accept a suggestion. Local names come from the sheet containing the formula. For quick insertion without the guided fields, choose **Formulas** and select a function.
- You can select cells with the arrow keys. Hold **Shift** to extend the range or turn on **Extend selection** and tap the other corner. **Esc** closes the picker without replacing the argument. Range addresses in the picker use A1. The inserted reference follows the current A1 or R1C1 setting.

See Microsoft’s [Insert Function guide](https://support.microsoft.com/en-us/excel/insert-function-in-excel) and [keyboard shortcuts](https://support.microsoft.com/en-us/accessibility/excel/keyboard-shortcuts-in-excel).

## Calculate and debug formulas

For these examples, choose English function names and commas between arguments. Open **F1 → Browse functions** for examples. On a new blank sheet, try the following entries one at a time.

| Cell | Formula | Expected result |
|---|---|---|
| `A1` | `=SEQUENCE(3,2)` | Numbers 1 through 6 across `A1:B3` |
| `D1` | `=BYROW(A1#,SUM)` | 3, 7, 11 down the column |
| `E1` | `=SCAN(0,D1#,LAMBDA(total,n,total+n))` | 3, 10, 21 |
| `F1` | `=XLOOKUP(7,D1#,E1#)` | 10 |
| `G1` | `=LET(amounts,E1#,MAX(amounts)-MIN(amounts))` | 18 |

`#` after an address refers to all the results of the formula at that address. If a range is blocked, clear the interfering cells and keep the formula in the upper left. For an existing fixed-size array, use **Edit → Array formula…**.

### Calculate several results with one formula

Paste this small ticket list in `A1` of a blank sheet.

```tsv
Screen	Seats	Ticket
East	4	A-12
West	8	B-56
East	6	A-78
```

| Enter in | Formula | What to look for |
|---|---|---|
| `E2` | `=SUBTOTAL({1,9},B2:B4)` | Average and sum appear side by side. Filter column A to East and they change from 6 and 18 to 5 and 10. |
| `E3` | `=RANK.EQ(B2:B4,B2:B4)` | The three ranks are 3, 1 and 2. Use `RANK.AVG` for the average position of tied values. |
| `F3` | `=REGEXEXTRACT(C2:C4,"[0-9]+")` | One ticket number per row, as text. |
| `E7` | `=SORT(A2:C4,{1,2},{1,-1})` | East comes first. Within each screen the larger count comes first. |
| `E11` | `=SORTBY(A2:C4,A2:A4,1,B2:B4,-1)` | The same ordering using separate key ranges. Equal keys keep their original order. |
| `E15` | `=REGEXEXTRACT("show 07 take 42","[0-9]+",1)` | All matches go across the row. The first keeps its leading zero. |

`FILTER` retains blanks for tests inside the formula. For example, remove `C4` and use `=LET(v,FILTER(A2:C4,A2:A4="East"),IF(ISBLANK(v),"-",v))` in `E17`. A dash replaces the missing ticket in the returned table. Without the test, a blank published to the sheet displays as zero.

See Microsoft’s [spilled array guide](https://support.microsoft.com/en-us/excel/dynamic-array-formulas-and-spilled-array-behavior) and [SORTBY reference](https://support.microsoft.com/en-us/excel/functions/sortby-function).

### Keep a formula the length of its data

Put `Door` in `A2` and `Stage` in `A4` on a blank sheet. Enter `=LEN(A.:.A)` in `C1`. The results are 4, 0 and 5. Add `Box` in `A5` and the list grows by one. Clear it to shrink the list again. The blank cell in the middle keeps its place.

| Formula | What stays |
| --- | --- |
| `=ROWS(A.:.A)` | Three rows, from the first entry through the last. |
| `=ROWS(A:.A)` | Four rows, including the empty first row. |
| `=ROWS(A1.:A9)` | Eight rows, from the first entry through row 9. |
| `=TRIMRANGE(A1:C9,3,0)` | All three columns, with empty rows removed at both ends. Put this outside A through C. |

The dot before the colon trims the start. The dot after it trims the end. Each optional setting in `TRIMRANGE(range, trim_rows, trim_columns)` takes 0 to keep everything on that axis, 1 for the start, 2 for the end or 3 for both. Both settings default to 3. A zero, `FALSE`, an error or a formula returning `""` occupies its cell. Trimming a completely empty range gives `#REF!`.

Blood checks sparsely populated ranges without building a million-cell array. A result that spills still has to fit on the sheet and within the spill size limit. Excel files use the future functions `_xlfn._TRO_LEADING`, `_xlfn._TRO_TRAILING` and `_xlfn._TRO_ALL`. Use an Excel version that supports [trim references and TRIMRANGE](https://support.microsoft.com/en-us/excel/functions/trimrange-function) to recalculate them.

### Summarize a list of worksheets

Make two sheets called `Jan` and `Feb`. Put the same ticket list in each, including the headers. On a third sheet enter `Jan` in `A2` and `Feb` in `A3`. Put the following formula in `B2`.

```excel
=SUMIF(INDIRECT("'"&A2:A3&"'!A2:A4"),{"East","West"},INDIRECT("'"&A2:A3&"'!B2:B4"))
```

Each row is a month. East and West start at 10 and 8 in both months. Change `Feb!B4` from 6 to 9. The second row now shows 13 and 8. Put `=SUM(B2#)` in `E2` to see the total of 39.

`INDIRECT` resolves the text against the workbook each time it calculates. If the sheet name can contain an apostrophe, replace each `A2:A3` in the formula with `SUBSTITUTE(A2:A3,"'","''")`. Update the list after renaming a sheet. A missing source gives `#REF!` on its row. Keep the arrays of references inside a function such as `SUMIF`, `COUNTIFS` or `SUBTOTAL`. An array of references cannot itself be displayed as worksheet values. See the [cross-sheet SUMIF example](https://exceljet.net/formulas/sum-across-multiple-worksheets-with-criteria).

### Check text results before changing Excel versions

Enter `A🐎B` in `A1`, `=LEN(A1)` in `B1` and `=B1*10` in `C1`. Open **Audit → Compatibility version…**, select the other version and choose **Preview changes**. Khartoum recalculates a copy. You can inspect a changed address or cancel without changing the workbook, pending calculations or undo history.

| Formula | Version 1 | Version 2 |
| --- | --- | --- |
| `=LEN(A1)` | 4 | 3 |
| `=B1*10` | 40 | 30 |
| `=FIND("B",A1)` | 4 | 3 |
| `=SEARCH("?b",A1)` | 3 | 2 |
| `=MID(A1,2,2)` | 🐎 | 🐎B |
| `=REPLACE(A1,2,2,"x")` | AxB | Ax |

**Apply & recalculate** updates the entire workbook, including pending edits in manual mode. Volatile formulas can change too. **Ctrl+Z** restores the previous state. Changes to hidden sheets and protected cells are counted without revealing the protected values. When you reopen a file in another application, check that the application supports the version you chose.

Khartoum starts new workbooks in Version 2. Excel workbooks without the [version marker](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/294f537a-8085-415a-82ad-979e2912c316) use Version 1. Khartoum keeps the setting in `.khartoum` and `.xlsx` files. It assumes Version 1 for converted Excel binary files, including `.xlsb`.

In [Microsoft’s Version 2](https://support.microsoft.com/en-us/excel/compatibility-versions), surrogate pairs count as one character in `LEN`, `MID`, `FIND`, `SEARCH` and `REPLACE`. Combining marks and variation selectors still count separately. In Version 1, cutting a pair in half produces an isolated UTF-16 unit. Khartoum displays the replacement character `�` for that unit. The two halves remain distinct from each other and from a typed `�`. Try `🐎` in A1, `=MID(A1,1,1)` in B1 and `=MID(A1,2,1)` in C1. In Version 1 both fragments display as `�`. Joining them in order with `=B1&C1` or `=CONCAT(B1:C1)` gives back `🐎`. Saved workbooks and values-only Excel exports use escaped text for isolated units. Keep both cells in the workbook when transferring them. Plain-text editors and CSV encoders can replace them permanently.

### Inspect a blocked array

Select a formula with `#SPILL!` and choose **Audit → Inspect spill…**. A dashed outline shows where the result would go. A solid outline marks an existing result. Select a child cell to find its formula. **Select range** highlights the rectangle. **Select occupied cells** selects entered values and formulas, including formulas that return empty text, while leaving merges, tables and other arrays out of the selection. Selecting cells never clears them.

To keep the original entries, choose **Move formula…**. Choose a starting cell on the same sheet. **Find space** checks for an empty rectangle nearby. **Preview move** runs Blood on a copy, shows changed results and lists direct formulas that would follow the move, including `A1#` references from another sheet. Expand a row for the two expressions. Check a known result with an optional cell and number. Khartoum compares the underlying number before display rounding. It checks the calculation again before applying. Undo reverses the entire move. [Try the seating list](agent.md#inspect-a-spill).

The move changes cell formulas. Styles stay with their original cells. Use an ordinary visible formula, automatic calculation and ungrouped, unprotected sheets. Choose a destination outside notes, other outputs, merges, tables, validation and linked data. Khartoum stops for ambiguous references such as larger ranges containing the old cell, indirect addresses, or a defined name that would need rewriting. It also stops if the output changes shape, a filter changes, an inaccessible result changes or a new error appears. Check nearby formulas that read currently blank cells and any position-dependent calculations before moving.

Excel stores [modern spill errors](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7a27b5fb-48a8-4a1c-b67a-2ca5edc07514) separately from their legacy `#VALUE!` fallback. Saved-result checks use the recognized error record. Pictures and unknown records have no comparable scalar. See Microsoft’s [spill troubleshooting guide](https://support.microsoft.com/en-us/excel/how-to-correct-a-spill-error) for other causes.

### Work with complete columns

On a blank sheet, put `East`, `West` and `East` in `A1:A3` and the quantities `5`, `10` and `2` in `B1:B3`. Enter the formulas outside columns A and B.

| Formula | Result |
| --- | --- |
| `=MAX(IF(A:A="East",ROW(A:A),0))` | 3 |
| `=SUM(B:B*ROW(B:B))` | 31 |
| `=SUM(ROW(A:A))` | 549756338176 |
| `=TEXTJOIN({" · "," / "},TRUE,A:B)` | East · 5 / West · 10 / East · 2 |
| `=COUNTBLANK(A:B)` | 2097146 |

Type `East` in `A307` and `4` in `B307`. The last East row changes to `307` and the weighted sum becomes `1259`. The first three formulas can use compressed row numbers. `SUM`, `COUNTBLANK` and `TEXTJOIN` can also skip long runs of unoccupied cells in a direct reference, even if you entered a value in the last row.

Blood can summarize a rectangular `SEQUENCE` of up to 1,048,576 entries without placing every number on the grid. For example, `=SUM(SEQUENCE(1000,1000))` returns `500000500000` and `=INDEX(SEQUENCE(1000,1000),900,99)` returns `899099`. The worksheet still limits visible spills to 250,000 cells. Calculations that would need an oversized intermediate array can return `#SIZE!`. Use a table or a bounded reference for those operations. Excel's [TEXTJOIN](https://support.microsoft.com/en-us/excel/functions/textjoin-function) accepts repeating delimiters. Keep the output of `TEXTJOIN`, `CONCAT` and `REPT` within 32,767 UTF-16 units.

### When a formula returns one number from many rows

On a blank sheet, put `N`, `S`, `N`, `S` in `A2:A5` and `3`, `50`, `15`, `7` in `B2:B5`. Enter `=MAX(IF(A2:A5="N",B2:B5))` in `C2`. It returns `15`, the largest value for N. The result occupies one cell, but the condition tests four rows. Saving as XLSX keeps that distinction.

In an older Excel file, the same text in an ordinary formula can return `50`. Excel tests only the intersecting row. At row 2 the test is true, so `MAX` receives the whole range `B2:B5`. A legacy array formula entered with **Ctrl+Shift+Enter** tests all four rows. Select the cell and check **Edit → Array formula…** before changing its behavior. To state the criterion directly, use `=MAXIFS(B2:B5,A2:A5,"N")`.

Named ranges work the same way. If `Amounts` names `A1:A3` and the three numbers are −3, −4 and −5, an older Excel workbook with `=ABS(Amounts)` in B2 shows 4. Enter `=SUM(ABS(Amounts))` in a new cell to total the three magnitudes. Exporting and reopening the file keeps 4 and 12. To change a single-result formula to a spill, choose **Edit → Array formula…** and select dynamic behavior. Leave space below it.

See Microsoft’s guides to [implicit intersection](https://support.microsoft.com/en-us/excel/implicit-intersection-operator) and [legacy array formulas](https://support.microsoft.com/en-us/excel/dynamic-array-formulas-vs-legacy-cse-array-formulas).

### Build a lookup table from separate columns

On a blank sheet, put the following four rows in `A1:B4`.

```text
Points	Stage
73	East
94	North
87	West
```

Enter `=CHOOSE({1,2},B2:B4,A2:A4)` in `D2`. Leave `D2:E4` clear for the result. It puts the stage first and points second. In another cell, `=VLOOKUP("North",D2#,2,FALSE)` returns `94`. You can also use `=XLOOKUP("North",B2:B4,A2:A4)`.

In `F2` enter `=IFS(A2:A4>=90,"A",A2:A4>=80,"B",TRUE,"C")`. In `G2` enter `=SWITCH(F2#,"A",3,"B",2,"C",1,0)`. The three results are `1`, `3`, `2`. Change `A2` to `96` and the first result becomes `3`. Each row uses its first match, so keep the stricter threshold first.

### Return more than one field

On a fresh sheet paste these rows into `A1:D5`.

```text
Code	Section	Price	Requested
KH-11	Balcony	12	KH-42
BA-80	Ground	20	XX-00
KH-42	Ground	25	KH-11
kh-43	Balcony	10
```

Enter `=VLOOKUP(D2:D4,A2:C5,{3,2},FALSE)` in `E2`. The first row returns `25` and `Ground`. The missing code in the second row gives two `#N/A` errors. The third returns `12` and `Balcony`. The field numbers control which columns to return and their order. Use `HLOOKUP` with a vertical list like `{2;3}` to return several rows.

In `E6` enter `=XLOOKUP("^KH-[0-9]+",A2:A5,B2:C5,"Missing",3,-1)`. The `3` requests a case-sensitive regular expression. The `-1` searches upward from the end. Lowercase `kh-43` is skipped, so the result is `Ground` and `25`. Change the code in `A5` to `KH-43` to get `Balcony` and `10`. `XMATCH` accepts the same match and search modes. Patterns use the Blood regular expression engine. Some advanced PCRE2 features are unavailable.

For an ordered list try `=XMATCH(42,{10;20;42;90},0,2)`. The result is position `3`. Search mode `2` assumes ascending order, and `-2` assumes descending order. Sorting in the wrong direction can give incorrect results. Use search mode `1` or `-1` for unsorted data, wildcards and regular expressions.

Microsoft documents [XLOOKUP](https://support.microsoft.com/en-us/excel/functions/xlookup-function), [XMATCH](https://support.microsoft.com/en-us/excel/functions/xmatch-function) and [regular expression searches](https://techcommunity.microsoft.com/blog/microsoft365insiderblog/new-regex-modes-for-xlookup-and-xmatch/4227613).

### Give a reusable function a default

Choose **Formulas → New function…**, name the function `ADD_TAX` and enter `amount, [rate]` under **Parameters**. Use the formula below. The 10% rate is an example.

```excel
=ROUND(amount*(1+IF(ISOMITTED(rate),0.1,rate)),2)
```

| Call | Result |
| --- | --- |
| `=ADD_TAX(100)` | 110 |
| `=ADD_TAX(100,0.07)` | 107 |
| `=ADD_TAX(100,0)` | 100 |
| `=ADD_TAX(100,)` | 110 |

Brackets declare an optional parameter. Keep optional parameters together at the end. Use the plain name in the function body. [ISOMITTED](https://support.microsoft.com/en-us/excel/functions/isomitted-function) detects a missing argument. A zero, an empty string and a reference to a blank cell all count as supplied. Use **Ctrl+F3** to edit the function or **Shift+F3** to fill in its arguments. The optional declaration survives Excel export as [`_xlop.`](https://xlcalc.pridelab.dev/xlcalc/docs/development/) and each use in the body as `_xlpm.`. Older versions of Excel can lack this syntax.

### Check the calendar behind a date

When a **.xlsx** calculation disagrees with a saved value, choose **Agent → Inspect → Check date settings**. The [Premiere walkthrough](agent.md#why-did-the-dates-change) shows how to check text date order and month names against a signed schedule, compare affected cells and apply both settings in a single undoable edit.

Excel's 1900 system displays serial 60 as `1900-02-29`. [Microsoft explains the historical exception](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365-apps/excel/wrongly-assumes-1900-is-leap-year). `EDATE(31,1)` and `EOMONTH(31,1)` both end on February 28, serial 59. In the 1904 system, February 29 really exists and serial 59 represents that day.

- `=TEXT(DATE(2024,2,29),"dd/mm/bbbb")` returns `29/02/2567`. Use `bb` for a two-digit Thai Buddhist year, `bbbb` for the full year and `yyyy` for the Gregorian year. The date serial stays the same.
- To get the month end for every date in `A2:A5`, enter `=MAP(A2:A5,LAMBDA(d,EOMONTH(d,0)))`. A direct multi-cell reference returns `#VALUE!` in `EDATE` and `EOMONTH`. Calculated arrays such as `A2:A5+0` work too.
- `N(A2:A5)` and `T(A2:A5)` read the first cell in a dynamic formula. To apply them to every value, use `MAP(A2:A5,N)` or `MAP(A2:A5,T)`.
- `DATEDIF` with `"YD"` counts the remaining whole months on the starting calendar and adds the final partial month. This can give surprising answers around leap days. Use `"D"` for total elapsed days.

### Match two ledgers

Open [Matinee-Revised.xlsx](../examples/Matinee-Revised.xlsx) and select `Orders!E22`. Choose **Review → Compare records… → Use original Matinee** and compare. [Match the receipts by ID](agent.md#compare-records-after-a-sort). All 22 rows moved, one seat count changed and a formula was replaced by a fixed $54. Enable formula comparison to find the overwrite. The [Excel report](../examples/Matinee-Changes.xlsx) lists each changed field and its old and new addresses.

Open [Turnstile.xlsx](../examples/Turnstile.xlsx) and choose **Review → Reconcile tables…**. [Check ticket sales against the bank](agent.md#match-ticket-sales-to-deposits) using both receipt and venue. Inspect a split deposit, find two errors that cancel in the grand total and export a filterable report. Use **Add to recipe** to check another pair of tables with the same headings.

### Check formula patterns

In [Continuity](../examples/Continuity.xlsx) the ticket register and the worksheet disagree by $360. Select `Shows!D9:G20` and choose **Review → Check formula patterns…**. Compare the source cells on either side of each exception, then select all three and choose **Review selected**.

| Cell | What to inspect | Result after applying |
|---|---|---|
| `F11` | The evening sale is blank. Fifteen seats at $24 are missing. | `=D11*E11` restores $360 in gross sales. |
| `F15` | A pasted number looks right today. | `=D15*E15` still gives $600. Change `D15` to 30 later and it becomes $720. |
| `G18` | The booking fee is added. The house should keep 80%. | `=ROUND(F18*(1-$J$9),2)` reduces $288 to $192. |

Check gross, register gap and house net before clicking **Apply 3 formulas**. Net rises by $192 and the gap closes. **Ctrl+Z** undoes the batch. [Save and repeat the checks](agent.md#find-a-broken-formula) on another closing report.

Like Excel’s [inconsistent formula warning](https://support.microsoft.com/en-us/excel/fix-an-inconsistent-formula), this flags patterns worth inspecting. A different formula can be deliberate. Khartoum uses matching neighbors on both sides and only offers a repair for expressions it can derive and recalculate safely.

### Inspect and recalculate

Use **Ctrl+F3** for **Name Manager**. A sheet-local name can override a workbook name. Use **F3** to paste a name, **Ctrl+Shift+F3** to create names from labels and **F1 → Use R1C1 references** to change how references are shown.

Select a formula and open **Audit**. Trace its precedents or dependents. **Explain formula…** shows the inputs, decisions and calculations beside the sheet. Click an input to keep the original explanation in view, or follow [the $288 example](agent.md#why-is-the-house-keeping-288-on-a-240-sale). **Evaluate formula…** steps through intermediate values. **Watch selection** keeps results visible as you visit other sheets. Use **Error checking** or **Trace error** when a cell fails. **Shift+F2** edits a note. **Ctrl+Shift+F2** adds a comment or a reply.

**Data → Calculation options…** offers automatic calculation, automatic except for data tables, and manual. **F9** recalculates the workbook and **Shift+F9** the active sheet. Enable iteration only for intentional circular references. Check convergence and the starting values when repeating a calculation. Under **Data → Date & region…** you can set the date order, language, region and date system. Changing between the 1900 and 1904 calendars changes how existing serial numbers are displayed.

## Bring in data and repeat the work

1. Use **Data → Import text or CSV…** for a delimited file. Check the delimiter, headings and column types before loading. Keep identifiers such as `00123` as text.
2. From a table or range, open **Data → Get & Transform…**. Set a query name, add steps such as filtering, splitting, grouping, joining or appending, and inspect intermediate rows. Pick **Load to** and apply the changes.
3. Revise the source and use **Data → Queries & Connections…** to manage saved work. **Refresh all queries** is available when the workbook has refreshable destinations. The [compatibility notes](compatibility.md) describe which Excel queries can travel.
4. For related tables, choose **Data → Data model…**. Connect a table of transactions to lookup tables by key, define measures and summarize them in a report. **Steeplechase** includes sales and seat measures. **Import model tables…** is a separate, opt-in reader for certain embedded Excel models.
5. Use **Data → Connected formulas…** to review worksheet data sources or explicitly request web and language results. The local calculation engine cannot supply a live market, translation or real-time feed by itself.

The **SQL** tab can query workbook data and the embedded database. A connected Vault installation adds shared SQL, object buckets and Redis. A portable copy can contain the database, results, hidden sheets and saved queries. Review these before sharing.

### Reconnect an Excel query to your own files

When you open an Excel workbook, Khartoum can recognize a supported `Csv.Document` or `Excel.Workbook` query that reads a literal `File.Contents` path. The workbook opens with its **saved results**. Khartoum does not read the original path. Reconnect during this session. To start again later, reopen the original Excel file.

1. Choose **Data → Queries & Connections… → Reconnect files…**. Select a query. Khartoum includes the other queries it needs. Different original paths with the same filename get separate pickers.
2. Choose the matching files on your device. Several queries can read one workbook. Khartoum can use visible worksheets, tables and simple rectangular workbook names. CSV queries keep the delimiter, column count and encoding. You can use UTF-8, Windows-1252, UTF-16LE or UTF-16BE. A header promotion stays in the steps.
3. Choose **Preview results**. Inspect the output, input rows and any differences from the saved table. The comparison counts changed cells in position and shows up to five examples. **Back** lets you replace a file. **Cancel** discards the preview.
4. Check **Link** only for tables you want to update on a later refresh. The original table must still be present, unchanged, visible, unprotected and have the expected columns. Leave it unchecked to keep its values independent.
5. Choose **Connect queries**. Khartoum saves the chosen input data, including columns removed by later steps. It still leaves the result cells untouched. Use **Data → Refresh All** when ready. Connecting and refreshing are separate undo steps.

A snapshot is a copy. Refresh reads that copy. To use a newer file, edit the connection and choose **Change source**. Save a `.khartoum` workbook to keep snapshots. To send a self-contained Excel file, use **Make inputs editable…** to expose each snapshot as a worksheet table, then **Export → Excel with Power Query…**. Inspect all input columns before sharing. The original paths and credentials stay out of the generated queries.

Khartoum supports a subset of [Excel.Workbook](https://learn.microsoft.com/en-us/powerquery-m/excel-workbook) and [Csv.Document](https://learn.microsoft.com/en-us/powerquery-m/csv-document). Folder scans, dynamic paths, servers and arbitrary M functions stay disconnected.

### Refresh one result or the whole workbook

Select a cell **inside** a linked result or PivotTable and press **Alt+F5** to refresh just that selection. Use **Data → Refresh All** or **Ctrl+Alt+F5** for all linked query results and PivotTables with values. If your system takes these shortcuts, open **F1** and search for **Refresh**.

Khartoum prepares the linked results first, then rebuilds reports from the new data. If one report reads another, it waits for that report. A new category can grow a PivotTable. Leave room beside and below each result. A blocked range, circular dependency or failed query prevents the entire update. One **Ctrl+Z** undoes a successful refresh.

For longer queries, choose **Cancel refresh** or press **Esc** in the grid while the request is pending. Once Khartoum starts writing the changes, use **Undo** instead. To update just the queries, choose **Data → Queries & Connections… → Refresh all queries**. Unloaded connections run when a result needs them. Reconnecting another workbook, selecting a new file or requesting a web service response remains a separate action.

The shortcuts follow Microsoft’s [external data refresh](https://support.microsoft.com/en-us/excel/refresh-an-external-data-connection-in-excel) and [PivotTable refresh](https://support.microsoft.com/en-us/excel/refresh-pivottable-data) commands.

## Combine monthly Excel files

Open [House Close](../examples/House-Close.khartoum) or its [Excel copy with Power Query](../examples/House-Close.xlsx). On **TicketInput**, change the gold quantity in `D2` from `8` to `12`. The **Close** sheet says **Refresh needed**. Choose **Data → Refresh All**. May gains four $18 tickets. Combined sales rise from 58 tickets and $1,514 to 62 tickets and $1,586. **Totals match** compares quantity and gross receipts. It cannot detect changes that leave those two totals unchanged.

### Preview the effect of a refresh

Open [House Close with a pending change](../examples/House-Close-Stale.xlsx) in Khartoum. Choose **Data → Preview refresh… → Preview changes**. Inspect the two changed receipts and the other 20 affected cells. The gross total rises by $36. **Check with recipe…** lets you run [the ticket checks](../examples/House-Close.khrecipe.json) on both calculations before deciding. **Apply refresh** updates this result in one undo step. See [Review a refresh](agent.md#review-a-refresh) for the worksheet and command line instructions.

### Build the underlying report from two files

1. In a new workbook choose **Data → Combine files…**. Select [May.xlsx](../examples/monthly/May.xlsx) and [June.xlsx](../examples/monthly/June.xlsx) together. If your browser supports folder selection, select their `monthly` folder instead. Both files contain a table called `Orders`. June stores prices before quantities and uses the 1904 calendar.
2. In **Navigator**, choose **Table · Orders**. Check that the preview contains 10 rows and five columns. Leave **Include source filename** selected. **Use source** opens Get & Transform. Columns line up by heading, so a file can keep its own order.
3. Choose **Add column → Custom column**. Name it `Gross` and type `=[@Qty]*[@Price]`. Choose **Add step**. Set the query name to `Receipts`, choose **Linked Excel table**, then **Load**. Enter `=SUM(Receipts[Gross])` outside the table, for example in `H2`. The total should be `1514`.
4. To make the imported rows editable, open **Data → Queries & Connections… → Make inputs editable…**. Review the raw columns. Check the box for the source, enter `TicketInput` as its table name, and choose **Create tables**. A new visible sheet holds the ten rows. All columns from the selected input are visible, even those removed by the query. A single Undo restores the snapshot.
5. Edit the inputs and refresh. Use **Export → Excel with Power Query…** to [export supported steps](#send-refreshable-steps-to-excel). Inspect the generated code. The Excel query reads the new table inside this workbook. It needs no folder path.

### Keep a file snapshot instead

Choose **Data → From Excel workbook…** for one workbook. You can import a table body without its header or total row, a visible worksheet, a rectangular part of a sheet such as `B4:E26`, or a visible name pointing to a single range. The navigator recalculates formulas in Khartoum and shows the values. Hidden rows, filtered rows and hidden columns inside the selection are included and flagged. Formula-like text remains text. Compare with the source when a formula needs an unsupported Excel feature.

With **Combine files…**, select a single group of workbooks, delimited text or JSON record arrays. Folder selection includes subfolders. The picker skips temporary Excel lockfiles, dot files and unsupported extensions. CSV and TSV headings come from the first row. Values start as text to preserve leading zeros. Use **Change type** for amounts. The source column holds base filenames. Identical names in two subfolders cannot be distinguished by that column.

Choose a sample workbook to specify the table, sheet or named range and column order. **Allow different columns** keeps extra fields and fills missing fields with nulls. A missing table or unreadable file blocks loading by default. Review the file list before enabling **Skip files with errors**. This option handles file-level errors. You can inspect or replace cell errors in Get & Transform.

A saved snapshot contains the input values, even rows you later filter out. **Refresh All** reruns steps against the stored values. To replace them, edit the query and use **Change source** to choose the new batch. Khartoum never reopens a folder in the background. Keep the plan and snapshot in a `.khartoum` file or portable HTML. Excel exports can include the results. Use editable input tables for refreshable Excel steps.

Use up to 32 files and 64 MiB per selection, with at most 16 MiB per text file. The combined data must fit the query limits of 50,000 rows, 256 columns, 250,000 cells including headings, and a 16 MiB saved plan. Workbooks with many formulas may take longer to preview. This local workflow follows Microsoft’s [Excel workbook navigator](https://learn.microsoft.com/en-us/power-query/connectors/excel) and [combine files](https://learn.microsoft.com/en-us/power-query/combine-files-overview) conventions.

## Refresh the box office report

Open **Example gallery → Matinee** or download the [Khartoum workbook](../examples/Matinee.khartoum) or [Excel workbook with Power Query](../examples/Matinee.xlsx). Everything the report needs is inside the workbook.

1. The **Orders** sheet holds 22 orders for 95 tickets. Check the opening gross of $2,358 on **Matinee**. Type `4` in the gold cell `B5` and press **Enter**. **Refresh needed** means the daily figures still reflect the previous minimum.
2. Choose **Data → Refresh All** or press **Ctrl+Alt+F5**. Twelve orders qualify for a total of 74 tickets and $1,878. Saturday leads with 28 tickets.
3. Inspect **Daily**. The **Admissions** query reads the minimum party size from the `GroupSize` table and filters `BoxOffice`. **Opening week** starts with seven dates and joins the sales for each day. Monday has only small parties. Wednesday had no sales at all. Both dates stay on the calendar.
4. Set the minimum to `12` and refresh. The report shows **No orders**. Set it to `1` and refresh to restore all sales. Print **Matinee** to get the entire report on one landscape page.

See [what travels to Excel](#send-refreshable-steps-to-excel) for connection settings and limits.

## Build a calendar with Get & Transform

1. Choose **Data → Get & Transform… → Change source**. Under **Get data from**, select **Date or number series**.
2. Choose **Calendar dates**, name the column `Date` and start at `2024-02-28`. Use five rows and step size 1, then **Use source**. The preview includes February 29 and ends on March 3. A step of 7 gives weekly dates. Negative steps count backwards.
3. Select the **Date** column heading. Choose **Add column → Date calculation**. Pick **Month name** and **Add step**. Repeat for **Day of week** with Monday first. Wednesday is 2 and Sunday is 6. **Replace original column** changes the input in place.
4. Use **Load to → Linked Excel table** and give the query a name. To change the start date later, click in the table and use **Data → Edit table query…**. After you update the connection, choose **Refresh table query** to update the cells.

Date calculations include quarter and week numbers, English names, period boundaries and intervals. Week 1 includes the first day of the month or year. Day numbers start at zero. By default weeks start on Sunday. A month shift from January 31 to February stops on the last valid day. Calendar series skip the fictitious February 29, 1900. The **Numbers** option accepts a decimal start and step.

### Match and summarize another table

Start with a list of venues. A second table has one row per ticket sale, with columns `Venue` and `Amount`. Select the venue column in the first query preview and use **Combine**.

- **Merge and summarize** adds values such as a count and sum per venue. Pick the sales table as the second source and match `Venue` to `Venue`. Use **Count rows**, then **Add measure → Sum** on `Amount`. A left join keeps venues without sales. Their count is zero and the sum is blank. An inner join drops them.
- **Join tables** returns one row per matching pair for an inner join. A shared key name appears once. Rename conflicting columns or choose **Merge queries** to select and prefix the columns to expand.
- **Rows → Filter by query value** uses another source as a parameter. Choose a column, comparison, parameter column and row. Row 1 means the first data row after the header. On refresh Khartoum reads the current value, so a change to a threshold takes effect without editing the steps.

Use **Advanced M** to check a query, load a `.pq` file, apply it or download the translated steps. Power Query’s list indexes start at zero. For example, `Limits{0}[Minimum]` reads the first data row. The translator accepts a subset of M and works with local inputs. It never executes arbitrary M programs. The generated text can use a different expression with the same supported steps.

See Microsoft’s [List.Dates](https://learn.microsoft.com/en-us/powerquery-m/list-dates), [date functions](https://learn.microsoft.com/en-us/powerquery-m/date-functions), [Table.Join](https://learn.microsoft.com/en-us/powerquery-m/table-join) and [Table.AggregateTableColumn](https://learn.microsoft.com/en-us/powerquery-m/table-aggregatetablecolumn) references.

### Split text and classify rows

In **Data → Get & Transform…**, start with a bookings table. Give each booking a `Ticket` such as `A-Parterre`, a numeric `Seats` count and a `Tier` such as `Press`.

1. Under **Add column → Extract split item**, select `Ticket`, enter `-` as the delimiter, count from the start, choose item 2 and name the result `Room`. The original ticket stays intact. A ticket without the delimiter gives `null`.
2. Choose **Add column → Conditional column** and name it `Class`. When `Tier` equals the text `Press`, return the text `Media`.
3. Choose **Add condition**. When `Seats` is greater than or equal to the number `5`, return `Group`. For **Otherwise**, select **Column** and `Room`. The first matching condition wins. Move the second condition up to give group bookings priority. A column can have up to 64 conditions.
4. **Load** the result, change the inputs and refresh. The saved query applies the rules again.

For a list of guests in a single cell, use **Columns → Split column → Each occurrence into rows**. Each guest gets a row with the same booking details. With **Respect CSV quotes** selected, `"Pérez, Ana",Bo` produces two guests. Splitting into a fixed number of columns can stop on extra fields or ignore them. Missing items are null. An explicitly quoted empty field is empty text.

**Combine → Cross join** pairs each row with every row from the second table. For example, 4 halls and 5 screening times produce 20 slots. Check the size before loading. Query results are limited to 50,000 rows, 256 columns and 250,000 cells counting the header. Use **Add column → Fixed value** to tag rows before appending another table.

See Microsoft’s [column split options](https://learn.microsoft.com/en-us/powerquery-m/table-splitcolumn) and [row ordering notes](https://learn.microsoft.com/en-us/power-query/common-issues). For a predictable order after grouping or joining, put a sort step last.

### Send refreshable steps to Excel

Choose **Export → Excel with Power Query…** for a workbook with saved Get & Transform connections or linked outputs. Review the list and **Inspect generated M**. Downloading creates a new XLSX. The open workbook stays as it was.

- Selected queries include the connections they depend on. **Connection only** has no output table. A linked worksheet gets an Excel table in the exported copy. Links to individual results stay attached to the corresponding table columns.
- Excel can refer to tables, names or generated series in the same workbook. For a plain range or an entire sheet the export defines a name covering its present extent. For a source that grows, use a table.
- The export skips SQL, file snapshots, unsupported steps and queries with missing dependencies. It excludes query credentials. All workbook sheets and saved results still travel, including those of unselected queries. Check the contents before sharing.
- Automatic refresh on open is off. On a copy, inspect **Data → Queries & Connections** in Excel, then use **Refresh All** to test the result. Only approve connections you recognize. Khartoum’s checks cover the workbook structure, generated M, independent readers and refresh after reopening in Khartoum. Refresh in desktop Excel is unverified.

The regular **Excel workbook (.xlsx)** export keeps supported local refresh instructions for Khartoum and writes ordinary results for Excel. **Excel values only** removes the queries. Keep a `.khartoum` copy to retain all local plans.

## Refresh a range from another workbook

Try this with a new workbook and [Playbill.xlsx](../examples/Playbill.xlsx).

1. Choose **Data → Workbook links… → New link…**. Select **Playbill.xlsx**, choose the **Quarter** sheet and set **Source range** to `A5:H9`. Keep the default local sheet name and choose **Create link**.
2. On your original sheet enter `=SUM('Linked Quarter'!B6:B8)`. The result is 20,791. Only the selected values were copied. You can close the other file.
3. In a separate copy of Playbill change `Jan!C8` from 235 to 236 and export it. In the first workbook choose **Data → Workbook links… → Refresh…**, select the revised file and review the changed values. After **Refresh values**, your total is 20,792.
4. Use **Break link…** to remove the refresh instructions while keeping the values and local formulas. Undo restores the link.

When a file already contains addresses such as `'[1]Sales'!C2`, choose the external source in **Workbook links**. Reconnect to a local sheet or table, use a saved snapshot if available, or use **Choose workbook…** to supply a replacement file. A saved snapshot can be stale or incomplete. For linked ranges, Khartoum copies only the requested addresses. For a table it copies the selected table, including all its columns. Refresh can resize a table if its headings still match and there is space.

File links recalculate the selected file locally. The linked copy holds values, including any selected hidden rows or errors that you approved. Source formulas, macros and file paths stay out of the copy. Every refresh needs a file selection. A standard XLSX export contains local data, ordinary formulas and Khartoum's refresh settings. In desktop Excel, the local formulas still work, and the external source needs to be linked separately if you want Excel to control refresh. See also Microsoft's [guide to workbook links](https://support.microsoft.com/en-us/excel/manage-workbook-links).

## Save, check and share

- **Ctrl+S** downloads a workbook backup. **Save a version…** and **Version history…** use the browser's local storage. Clearing site data or losing access to a browser profile can also remove those local versions.
- **Export → Khartoum workbook** keeps editable Khartoum features. **Portable workbook (.html)…** includes a runnable copy of the application. Only open executable HTML from trusted sources.
- **Export → Excel compatibility…** compares results and features before you hand off a file. **At import** compares the saved answers from your original XLSX with the first calculation. [Recheck](compatibility.md#find-the-cause-of-a-changed-answer) compares them again after you correct dates or reconnect a source. **Test XLSX** exports and reopens a copy locally. Inspect any changes, then choose **Download tested XLSX**. This check runs in Khartoum. Verify important files in the Excel version your recipient uses.
- Choose **Excel values only (.xlsx)** for a static copy, **Excel template (.xltx)** for a reusable layout or **Print / PDF…** for fixed pages. CSV and TSV contain one sheet's text. Keep the original for formats, macros and features the recipient may need.

[Analysis](analysis.md) · [Forecasting](forecasting.md) · [Compatibility, evidence and limits](compatibility.md)
