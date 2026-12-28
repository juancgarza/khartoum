# Khartoum worksheet

**Horse Sheets in Blood**

Open [Khartoum.html](Khartoum.html) locally in a modern browser. For the sample server and bucket workflows, run `./launch.sh --demo` from the parent directory and use [the demo URL](http://127.0.0.1:6390/_vault/app?demo=stable). See the [connected walkthrough](../README.md#follow-a-change).

Start with the [workbook guide](docs/excel.md), [analysis examples](docs/analysis.md), [forecasting guide](docs/forecasting.md) or [Excel compatibility report](docs/compatibility.md). From the workbook name menu, open **Example gallery** to explore nineteen working examples. In [Nightfall](examples/Nightfall.xlsx), [meet a delivery deadline](docs/agent.md#meet-a-delivery-deadline) while keeping a confirmed booking. In [Standby](examples/Standby.xlsx), [inspect a blocked seating list](docs/agent.md#inspect-a-spill), preview moving the formula and check the total before changing the sheet. In [Projector](examples/Projector.xlsx), change `G5` from `100` to `250` and compare the two payoff schedules. [Build a plan](docs/excel.md#compare-two-payment-plans) with **Data → What-if analysis → Loan planner**. Change `B5` to `4` in [Matinee](examples/Matinee.xlsx) and choose **Data → Refresh All** to see group sales by day. In **Weekend**, press **Alt+=** to total six shows in one step. [Playbill](examples/Playbill.khartoum) is a separate workbook for group editing, custom views and page breaks.

## Find your way around

Open **View → Navigation…** to [search across tabs](docs/excel.md#navigate-a-large-workbook) for a table, PivotTable, named range, chart, picture or form control. Press **Enter** to jump to the item or **Shift+F10** for available actions. Enable **Sheet number** in the status bar for a shortcut.

Click the workbook name for files, copies and version history. The small red book in the demo opens the guide. The horse mark opens Appearance. Try the high-contrast dark Blood palette or Paper, preview different row heights, choose table type and set grid contrast. The [design sandbox](design/README.md) understands the same settings. Changing the interface leaves workbook data, styles and printed output intact.

| Shortcut | Action |
|---|---|
| F1 or Ctrl/Cmd+Shift+P | Find a command, worksheet or address |
| Alt+1, 2, 3, 4 | Switch to Sheet, SQL, Buckets or Redis |
| F6 or Shift+F6 | Move forward or backward between controls, the grid and the sheet tabs |
| F2 or double-click | Edit in the cell |
| Enter or Esc | Commit or cancel the edit |
| F4 during formula entry | Cycle the locks on a reference |
| Tab in formula suggestions | Insert the highlighted function |
| Alt+= | AutoSum the numbers above or to the left. Include empty edges to total a block. |
| Ctrl+Q | Preview conditional formatting, charts, totals, tables and sparklines with [Quick Analysis](docs/excel.md#quick-analysis-in-one-minute) |
| Ctrl/Cmd+F | Find or replace |
| Ctrl/Cmd+Z | Undo an edit or a whole macro |
| Ctrl/Cmd+S | Download the current workbook |

Use the address box for `B2`, `Horses!B2` or a distant cell such as `XFD1048576`. Drag over a range after an operator or opening parenthesis to insert references into a formula. Drag the selection handle to fill neighboring cells. Internal clipboard operations can rebase formulas, including mixed and absolute references.

### Work with a sheet

- [Split a worksheet](docs/excel.md#compare-distant-cells-in-one-sheet) into two or four panes with **View → Split**. Click a pane or press **F6** to move between them.
- Use **Format → Cell styles…** to [apply a named style](docs/excel.md#reuse-formatting-with-cell-styles), change it across tabs or merge styles from another workbook.
- Open [Workbook statistics](docs/excel.md#check-workbook-size-and-unused-formatting) with **Ctrl+Shift+G**. Choose **Check performance…** to inspect excess blank-cell formats and unused styles before removing them.
- Insert, delete and resize rows and columns. Freeze panes, hide rows or tabs, merge cells, add notes, hyperlinks and checkboxes, and use number formats or conditional formatting.
- [Combine monthly workbooks](docs/excel.md#combine-monthly-excel-files) with **Data → Combine files…**. Open [House Close](examples/House-Close.xlsx), change `TicketInput!D2` to `12` and refresh. The total rises from $1,514 to $1,586.
- [Profile columns](docs/excel.md#check-a-column-before-using-it) with **Data → Column profile…**. Check missing or repeated values, jump to errors and add a report to the workbook. The same Blood calculation runs on Get & Transform previews.
- Turn a range into an Excel table with Ctrl+T. Use **Data → Data form…** to [find or edit one record](docs/excel.md#edit-one-record-at-a-time). Add calculated columns, a totals row or row cards. Use **Data → Get & Transform** to [generate a calendar, filter with a parameter or summarize another table](docs/excel.md#build-a-calendar-with-get--transform).
- [Drag fields between PivotTable areas](docs/analysis.md#rearrange-a-report-beside-the-sheet) with **Data → PivotTable Fields…**. Filter the report with slicers or timelines and double-click a value to see the records. For live summaries, try `GROUPBY` and `PIVOTBY`. See [Grandstand and Tack Room](docs/analysis.md#follow-a-total-back-to-its-orders).
- Use **Data → What-if analysis** for Goal Seek, one- and two-input tables and scenarios. **Data → Solver** supports linear, integer, binary and smooth continuous models. **Data analysis** builds 19 types of worksheet reports.
- Select a range to chart it. Try labels, secondary axes, trendlines, error bars, sparklines and chart sheets. [Silks](examples/Silks.khartoum) shows trends beside scores, and [Box Office](examples/Box-Office.khartoum) connects form controls to a printable quote.
- Use Shift-click to group tabs, then make one edit across them. Choose **View → Custom views** to recall a layout. In **Page break preview** move a boundary to adjust the next page. **Print / PDF** opens the page preview. Use **Print with sheet** in an individual chart’s editor to include or exclude it from the PDF. The [sample PDF](examples/Stable-budget.pdf) shows the original budget.

## Formulas

Choose **View → Formula language…** to [write and translate formulas](docs/formula-language.md) in English, Spanish, French, German, Brazilian Portuguese, Italian or Dutch. Choose decimal and list separators separately. Save a `.khartoum` copy to keep those preferences.

Press **Shift+F3** to [build or edit a formula](docs/excel.md#build-a-formula-one-argument-at-a-time). Pick a range on any visible sheet and preview the result in Blood. While editing, press **Ctrl+A** just after a function name to fill in its arguments.

The browser runs the same Blood evaluator as the terminal, compiled to WebAssembly. The engine uses English names, comma-separated arguments and UTC dates. The editor can display formulas in seven languages. The browser keeps entered formulas separate from calculated and spilled cells. The shared engine exposes 525 names, including aliases. The worksheet offers 14 named helpers, one of which also has a built-in implementation (`JOIN`). This makes 538 distinct names in the function picker. Try `=JOIN(",",UNIQUE(A2:A8))`.

Use **Audit → Compatibility version…** to [preview how emoji affect Excel formulas](docs/excel.md#check-text-results-before-changing-excel-versions). To find the last matching row in a column, try [whole-column calculations](docs/excel.md#work-with-complete-columns).

Function behavior can differ from Excel and Google Sheets. **Data → Date & region…** sets the date system, regional formatting and language. The B text functions approximate double-byte behavior in selected East Asian regions. `LINEST` handles redundant predictors. `INFO` omits private host and viewport details. Check important results using the [compatibility tools](docs/compatibility.md). The browser handles up to 1,024 sheets, 250,000 cells per spilled result and 2,000,000 intermediate matrix elements per calculation. Collision checks preserve the cells under a blocked spill.

Open [Formula-lab.khartoum](examples/Formula-lab.khartoum) or [Formula-lab.xlsx](Formula-lab.xlsx). Select `F10` on the Formula lab tab to inspect the lookup. Cells `F27` and `F28` use the other sheets and initially yield `29535` and `9845`. Right-click **Inspect cell** for direct references. Named ranges and user-defined `LAMBDA` functions are available in the formula tools.

Try these in blank cells in the demo. Leave room below a spilling formula.

```text
=SUM(Expenses!B10:G10)
=XLOOKUP("Training",Expenses!A2:A9,Expenses!H2:H9)
=FILTER(Expenses!A2:A9,Expenses!H2:H9>3000)
=LET(months,Expenses!B10:G10,ROUND(AVERAGE(months),2))
=REDUCE(0,Expenses!B10:G10,LAMBDA(acc,n,acc+n))
=SPARKLINE(Expenses!B2:G2)
```

The helpers are `ARRAYFORMULA`, `ARRAY_CONSTRAIN`, `COUNTUNIQUE`, `FLATTEN`, `JOIN`, `REGEXMATCH`, `SPLIT`, `TO_TEXT`, `ISBETWEEN`, `SPARKLINE`, `ADD`, `MINUS`, `MULTIPLY` and `DIVIDE`. They implement the signatures in the catalog. For example, `SPARKLINE` returns a string of bar characters. Used helpers travel as named definitions in XLSX and need a compatible calculation engine to recalculate.

## SQL and linked sheets

| Source | Data |
|---|---|
| Workbook sheets | Current evaluated cells, one table per sheet, with headers on row 1 |
| Embedded SQLite | A separate database inside the workbook, running in a Blood WebAssembly worker |
| Vault SQL | The local service's user database, shared with PostgreSQL clients |
| Vault catalog | Read-only views of objects, events, tags, keys, streams and pending work |
| Bucket files | Selected files or prefixes, optionally joined to workbook tables |

In **SQL**, choose a table or saved query. Review the editor and choose **Run query**. Selecting a saved query in the installed app fills the editor. The command history and drafts remain local to the open workbook session. Use a linked sheet when the result should refresh, or insert a one-time copy. Keep room for a result to grow. Refresh checks for collisions with existing cells.

```sql
SELECT Category, Mar, "H1 total"
FROM Expenses
WHERE Category NOT IN ('Total expenses', 'Budget', 'Remaining')
  AND Mar >= @{Expenses!D3}
ORDER BY Mar DESC
```

Cell inputs bind as parameters. A one-dimensional range can supply a list such as `IN (@{Horses!A2:A4})`. Quoted strings and comments are left alone. Live following for server and catalog queries is opt-in. Refresh waits during dialogs and pauses in a background tab. Changing the linked sheet, editing the workbook or closing it stops following. Undo restores the pre-refresh values.

In **Buckets**, browse folders, preview an object, upload files, resume multipart transfers, compare versions, restore earlier data or save a worksheet. A file query can use `files` in the browser or `S3Object` for server-side selection. The folder reader combines CSV, TSV, JSON and JSON Lines by column name. It adds `_key`, `_row` and `_version`, up to 100 files and 12 MiB. Server selection reads one plain or gzip object with at most 16 MiB uncompressed and 50,000 rows.

Use **Redis** to inspect keys, run a single command, read a bucket stream or link it to a sheet. **Consumer groups** lets you start at the beginning or with future entries. **Read next** assigns work. Viewing a payload leaves its delivery count untouched. **Claim idle** transfers eligible assignments and can clear stale pending IDs whose payloads were deleted. Use a meaningful idle threshold. Acknowledging marks work complete for the group. It leaves the stream entry available to other groups.

## Files and recovery

- **Local workbooks**, **Save a version** and **Version history** use browser storage. Saving another copy in a stale browser tab can create a separate document. Storage depends on browser permissions, free space and the current origin. Export important work for recovery.
- **Compare with file** accepts a workbook, portable Khartoum HTML, CSV or TSV. Workbook comparison matches visible tabs and addresses by input text, including formulas. Delimited files compare to calculated values. A single edit can therefore produce several changes. Styles are excluded. Filter changes, jump to a cell, save the report as CSV or add it as a worksheet.
- **Export → Khartoum workbook** preserves the application model. **Portable workbook (.html)** bundles the application and snapshot together. You can omit scripts, saved queries and the embedded database on export. Review the visible data, hidden tabs, query results and file contents before distributing any workbook. Treat an HTML workbook like any other executable web page.
- **Excel workbook (.xlsx)** carries supported formulas, styles, names, validation, tables, PivotTables, charts, drawings, controls, review data, analysis models and print settings. Use **Excel compatibility…** to compare saved answers, recheck after edits, preview different date settings and inspect a test export. **Excel values only** keeps computed results. VBA, external links, complex models, drawings and unsupported formatting can be lost. Keep the original file. CSV and TSV omit formatting and workbook-level features.
- The virtual grid spans 1,048,576 rows and 16,384 columns. A workbook can have 1,024 tabs. Many rectangular editing tools limit a single operation to 250,000 cells. The file picker limits input to 64 MiB. Individual decoders have further limits. Dense models, large arrays and many dependencies can exhaust browser memory well before the address limit.

## Workbook agents

[Investigate a workbook](docs/agent.md#investigate-a-workbook) with **Review → Investigate workbook…** or open **Khartoum-Investigate.html** in the agent kit. Blood chooses the next check from the evidence. Inspect the path, try known inputs on copies and review a single proposed edit against an independent result. Try it with three exchange rates and a $4,380 receipt.

[Find when a result changed](docs/agent.md#when-did-the-result-change) with **Review → Show changes…**. Follow a numeric cell through local versions, inspect a revised formula or check a saved pair without restoring the whole workbook.

[Intermission](examples/Intermission.xlsx) has 13 errors across two worksheets. Select `Statement!E5` and choose **Review → Trace issues…**. [Follow four paths to one receipt](docs/agent.md#trace-issues) and test the cashier’s rate against a known total before approving a change.

[Encore](examples/Encore.xlsx) sold more seats and earned $120 less. Select `Settlement!E5` and choose **Review → Explain a change…** with [the earlier file](examples/Encore-Earlier.xlsx). [Trace the price cut](docs/agent.md#why-did-the-theater-keep-less), test a minimum distributor payment and ask for the smallest set of earlier inputs that would [reach $1,200](docs/agent.md#reach-a-target). The [Excel report](examples/Encore-Target.xlsx) includes every candidate and the calculation behind the choice.

Open **Turnstile** and choose **Review → Reconcile tables…**. [Match ticket sales to deposits](docs/agent.md#match-ticket-sales-to-deposits), examine the rows behind each difference and save the checks for next time. Then [test a proposal before applying](docs/agent.md#check-a-proposal-before-applying) with an independently selected recipe.

Choose **Review → Agent workbench…**. With **Projector** open, choose **Compare Plan!G5** to recalculate its saved payment choices. Review any row, then choose whether to apply it. **Recipes** repeats inspection and comparison steps without editing the workbook. No model or connection is required.

On **Continuity**, select `B8:H20` and choose **Review → Check table…**. [Choose rules and test two workbooks](docs/agent.md#check-every-row). Open the [Excel comparison](examples/Continuity-Report.xlsx) to see which checks changed after the repair.

Choose **Audit → Worksheet relationships…** to see [which sheets feed a report](docs/excel.md#see-how-worksheets-are-connected). Follow an input range or formula cell, export the links to Excel, or repeat the check with [a recipe](examples/Matinee-Links.khrecipe.json).

In **Continuity**, select `Shows!D9:G20` and choose **Review → Check formula patterns…**. Review three suggested repairs and watch a $360 gap close. The [closing checks](examples/Continuity.khrecipe.json) fail before the repairs and pass after them.

The [agent guide](docs/agent.md) walks through an offline [recipe](examples/Projector.khrecipe.json), a [Goal Seek proposal](examples/Matinee.khplan.json) and the optional command line. To serve one open file over MCP, run `npm ci --ignore-scripts` and `npm run build` in `agent/`, then `node dist/khartoum.cjs --sheet Orders --tools overview,read_range,column_profile ../examples/Matinee.xlsx mcp`. Formula source is opt-in.

## Macros in Blood

Open **Macros** to edit, record, preview and run a script. The browser and terminal share Blood's interpreter for variables, substitution, procedures, branches and loops. Expressions in the browser use the workbook model. The native interpreter uses the single-sheet engine. Neither host launches a script just because a file opened. Review scripts before running them. A macro runs on an isolated working copy, with a single undo step on success.

Try [automate.khm](automate.khm) on **Expenses**. It adds a review column and flags categories with half-year spending of at least 3,000. The following smaller example fills one column.

```text
LET limit = 3000
SET I1 Review
FOR row = 2 TO 9
    IF H${row} >= ${limit} THEN
        SET I${row} Review
    ELSE
        SET I${row} OK
    END IF
NEXT row
ASSERT I2 Review
```

| Form | Effect |
|---|---|
| `LET rate = 1.1` | Evaluate a scalar expression for later substitution |
| `FOR n = 1 TO 5 STEP 2`, `NEXT n` | Count with a nonzero integer step |
| `IF ... THEN`, `ELSE`, `END IF` | Execute a branch |
| `SUB Tag`, `END SUB`, `CALL Tag` | Define and call a procedure |
| `SET A1 =B1*C1`, `TEXT B1 "Hay"` | Assign a cell or quoted text |
| `TABLE Sales A1:E8 TOTALS` | Name a block with text headings and an existing totals row. Omit `TOTALS` for a regular last row. [Use the same script in both hosts](docs/excel.md#automate-the-weekend-ledger). |
| `FILL D2:D4 =B2*C2` | Translate relative references from the top-left cell |
| `FREEZE D2:D4`, `CLEAR F1:F4` | Replace formulas with values, or clear cells |
| `CLONE Forecast`, `USE Base` | Create and switch between temporary scenarios |
| `ASSERT D6 15060`, `ASSERT =D6>0` | Abort when an expected value or condition fails |
| `SOLVE MAX D3 B2:C2 D4:D5<=E4:E5 B2:C2=INT` | Maximize D3 under resource and whole-number constraints |
| `SOLVE MIN C1 A1:B1 NONLINEAR FREE` | Optimize a smooth formula with unconstrained continuous inputs |
| `SOLVE SAVED` | Run the current sheet's saved Solver model in the browser |
| `SHEET "Expenses"`, `STYLE E2:E4 Currency Bold` | Switch workbook tabs and style a range in the browser |

Use one uppercase command per line and `#` for whole-line comments. Write `${name}` to substitute a variable and `$$` for a literal dollar sign, as in `$$D$$5`. The script language supports up to 100,000 instructions and 100,000 cell writes per run, 32 levels of procedure calls and 32 scenarios including Base. It has no shell or network commands. Excel VBA is unsupported.

## Native terminal and batch mode

Run the following in `khartoum/`. Windows-style paths or names with spaces should be quoted by the shell.

```sh
./khartoum --edit stable.tsv
./khartoum --functions
./khartoum --eval 'SUM(A1:A3)' A1=2 A2=3 A3=4
./khartoum --eval 'SORT(UNIQUE(A1:A3))' A1=5 A2=2 A3=5
./khartoum --eval 'SEQUENCE(3,2)' --csv
printf '=D3*10\t=SUM(C1#)\t=SEQUENCE(3,2)\n' | ./khartoum -
./khartoum stable.tsv --get D6 B2=40
./khartoum ticket-sales.tsv --macro ticket-sales.khm --eval 'SUM(Sales[Total])'
./khartoum stable.tsv --macro audit.khm --get B9
./khartoum stable.tsv --macro forecast.khm --sheet Forecast --get E5
./khartoum stable.tsv --macro forecast.khm --sheet Base --get D6
./khartoum stable.tsv --macro forecast.khm --sheet Forecast --source > scenario.tsv
printf 'units,price,total\n3,7,=A2*B2\n' | ./khartoum - --csv --get C2
```

The three-cell sum is 9. Changing the hay count to 40 raises the annual cost to 16,800. [forecast.khm](forecast.khm) keeps 15,060 in Base and 16,800 in Forecast. [audit.khm](audit.khm) adds a review flag and checks the annual cost. Overrides apply before a macro. `--get` returns one calculated cell and `--source` preserves formulas in a full export. Use a different output filename. The terminal saves back to the original path in CSV or TSV according to its extension.

Use arrow keys to move and `>D6` followed by Enter to jump. Type to replace, `/E` to edit, `/B` to clear, `/M` for a macro file, `/U` to undo, `/S` to save and `/Q` to quit. Esc cancels input. Ctrl+C discards unsaved edits. The editor uses a Unix controlling terminal and fixed-width ASCII display. Non-ASCII characters in unedited cells remain in the file. The keyboard model draws on Dan Bricklin's [VisiCalc reference card](http://www.bricklin.com/history/refcard1.htm). VisiCalc file formats are outside its scope.

The native engine implements 525 function names, including conditional aggregates, lookup, text, date, finance, statistics, `LET`, `LAMBDA` and `REDUCE`. It accepts A1 references, `=SUM(B2:B4)` and the classic `@SUM(B2...B4)` spelling. It uses f64 arithmetic and one sheet per delimited file. Use the browser for cross-sheet references, styled workbooks and XLSX.

Array formulas spill into adjacent cells. In the last `printf` example with `SEQUENCE`, `C1:D3` holds 1 through 6. `A1` returns 60 and `B1` sums the spill to 21. If an input occupies a destination cell, the formula returns `#SPILL!`. In the editor, select any result and press `/E` to edit the source formula. Saving or running `--source` keeps the formula and leaves its calculated children out of the file. `--eval` writes an array as TSV or CSV. Large rectangular scans have a one-million-cell bound.

Blood callers can opt into these grid semantics with `sheet.enable_spills()`. After an edit, the first read recalculates formulas, including forward references to calculated children. `sheet.eval_grid(expression, csv)` enables spills and returns delimited results. The default single-cell API keeps a sparse cache with transitive dependency invalidation.

See [Development](../DEVELOPMENT.md) to compile or test these components.
