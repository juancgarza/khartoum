# Khartoum worksheet

**Horse Sheets in Blood**

Open [Khartoum.html](Khartoum.html) locally in a modern browser. For the sample server and bucket workflows, run `./launch.sh --demo` from the parent directory and use [the demo URL](http://127.0.0.1:6390/_vault/app?demo=stable). See the [connected walkthrough](../README.md#follow-a-change).

## Find your way around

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
| Ctrl/Cmd+F | Find or replace |
| Ctrl/Cmd+Z | Undo an edit or a whole macro |
| Ctrl/Cmd+S | Download the current workbook |

Use the address box for `B2`, `Horses!B2` or a distant cell such as `XFD1048576`. Drag over a range after an operator or opening parenthesis to insert references into a formula. Drag the selection handle to fill neighboring cells. Internal clipboard operations can rebase formulas, including mixed and absolute references.

### Work with a sheet

- Insert, delete and resize rows and columns. Freeze panes, hide rows or tabs, merge cells, add notes, hyperlinks and checkboxes, and use number formats or conditional formatting.
- Select a rectangle with headers to filter, sort, remove duplicates, split text or build a pivot summary. Formula-based summaries recalculate values. Regenerate the summary to pick up new categories. Data validation supports lists, ranges and rules.
- Insert a chart from a selection. Choose column, bar, line, area, stacked column, scatter, pie or doughnut. Move, resize or edit individual charts. A chart can be saved as SVG or PNG. The starting budget has two additional sample plots tied to its category and month layout.
- Use **Print / PDF** for a page preview and print settings. Save to PDF from the browser's print dialog. The [sample PDF](examples/Stable-budget.pdf) shows the original budget.

## Formulas

The browser runs the same Blood evaluator as the terminal, compiled to WebAssembly. Use English names, comma-separated arguments and UTC dates. The browser keeps entered formulas separate from calculated and spilled cells. The shared engine exposes 492 names, including aliases. The worksheet offers 14 named helpers, one of which also has a built-in implementation (`JOIN`). This makes 505 distinct names in the function picker. Try `=JOIN(",",UNIQUE(A2:A8))`.

A supported name does not guarantee every Excel or Google Sheets behavior. For example, the B text functions use the English single-byte convention, `INFO` omits private host and viewport details, and rank-deficient regressions can return `#NUM!`. Unit conversion, number formats, financial calendars, error propagation and Excel chart interchange have narrower coverage than desktop Excel. Verify sensitive models against known outputs. The browser handles up to 128 sheets, 250,000 cells per spilled result and 2,000,000 intermediate matrix elements per calculation. Collision checks preserve the cells under a blocked spill.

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
- **Excel workbook (.xlsx)** carries supported formulas, styles, names, notes, validation and native charts. **Excel values only** keeps computed results when recalculation is undesirable. Original VBA, external links, complex drawings, pivot objects and unsupported formatting may be lost. Preserve the source file and check totals after a round trip. CSV and TSV omit formatting and workbook-level features.
- The virtual grid spans 1,048,576 rows and 16,384 columns. A workbook can have 128 tabs. Many rectangular editing tools limit a single operation to 250,000 cells. The file picker limits input to 64 MiB. Individual decoders have further limits. Dense models, large arrays and many dependencies can exhaust browser memory well before the address limit.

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
| `FILL D2:D4 =B2*C2` | Translate relative references from the top-left cell |
| `FREEZE D2:D4`, `CLEAR F1:F4` | Replace formulas with values, or clear cells |
| `CLONE Forecast`, `USE Base` | Create and switch between temporary scenarios |
| `ASSERT D6 15060`, `ASSERT =D6>0` | Abort when an expected value or condition fails |
| `SHEET "Expenses"`, `STYLE E2:E4 Currency Bold` | Switch workbook tabs and style a range in the browser |

Use one uppercase command per line and `#` for whole-line comments. Write `${name}` to substitute a variable and `$$` for a literal dollar sign, as in `$$D$$5`. The script language supports up to 100,000 instructions and 100,000 cell writes per run, 32 levels of procedure calls and 32 scenarios including Base. It has no shell or network commands. Excel VBA is unsupported.

## Native terminal and batch mode

Run the following in `khartoum/`. Windows-style paths or names with spaces should be quoted by the shell.

```sh
./khartoum --edit stable.tsv
./khartoum --functions
./khartoum --eval 'SUM(A1:A3)' A1=2 A2=3 A3=4
./khartoum stable.tsv --get D6 B2=40
./khartoum stable.tsv --macro audit.khm --get B9
./khartoum stable.tsv --macro forecast.khm --sheet Forecast --get E5
./khartoum stable.tsv --macro forecast.khm --sheet Base --get D6
./khartoum stable.tsv --macro forecast.khm --sheet Forecast --source > scenario.tsv
printf 'units,price,total\n3,7,=A2*B2\n' | ./khartoum - --csv --get C2
```

The three-cell sum is 9. Changing the hay count to 40 raises the annual cost to 16,800. [forecast.khm](forecast.khm) keeps 15,060 in Base and 16,800 in Forecast. [audit.khm](audit.khm) adds a review flag and checks the annual cost. Overrides apply before a macro. `--get` returns one calculated cell and `--source` preserves formulas in a full export. Use a different output filename. The terminal saves back to the original path in CSV or TSV according to its extension.

Use arrow keys to move and `>D6` followed by Enter to jump. Type to replace, `/E` to edit, `/B` to clear, `/M` for a macro file, `/U` to undo, `/S` to save and `/Q` to quit. Esc cancels input. Ctrl+C discards unsaved edits. The editor uses a Unix controlling terminal and fixed-width ASCII display. Non-ASCII characters in unedited cells remain in the file. The keyboard model draws on Dan Bricklin's [VisiCalc reference card](http://www.bricklin.com/history/refcard1.htm). VisiCalc file formats are outside its scope.

The native engine implements 492 function names, including conditional aggregates, lookup, text, date, finance, statistics, `LET`, `LAMBDA` and `REDUCE`. It accepts A1 references, `=SUM(B2:B4)` and the classic `@SUM(B2...B4)` spelling. The model is sparse, with cached formula results and transitive invalidation of dependencies. It uses f64 arithmetic and one sheet per delimited file. A terminal cell displays the top-left value of an array expression. Large rectangular scans have a one-million-cell bound. Use the browser for cross-sheet references, dynamic spills, styled workbooks and XLSX.

See [Development](../DEVELOPMENT.md) to compile or test these components.
