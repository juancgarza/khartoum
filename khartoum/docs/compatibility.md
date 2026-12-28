# Excel compatibility

Khartoum calculates formulas in Blood. The browser runs the compiled WebAssembly evaluator locally. A workbook can look right on first open and still behave differently after a value changes. For an important workbook, check a few known inputs, totals and printouts in the version of Excel your recipient uses.

## Check your own workbook

1. Keep the original. Open a copy through the **workbook name → Open workbook…** menu. In the import report choose **Review saved results**. You can reopen the comparison from **Export → Excel compatibility… → At import**.
2. Look for changed results, unavailable values, skipped cells and manual calculations. The import comparison covers the initial calculation. Its working copy of the original answers is kept in this browser session. The comparison stops collecting after 250,000 formula entries or 8 million characters.
3. Choose **Recheck** to compare the current results with the original file. Use **Date & region…** for ambiguous dates and **Workbook links…** to supply a source. For manual or iterative formulas, check **Data → Calculation options…**. Press **F9** to recalculate.
4. Save a `.khartoum` copy. Choose **Export → Excel compatibility… → Test XLSX** to write an Excel file in memory, reopen it locally and compare the two workbooks. The report checks sheet names, formulas, displayed data, array sizes and counts of features such as charts and tables.
5. Review changes and choose **Download tested XLSX**. Check refresh, filters, chart ranges, print layout and a sample edit in the destination application. Keep your Khartoum copy for further work.

## Find the cause of a changed answer

Choose **Export → Excel compatibility…**. **At import** keeps the first comparison. **Recheck** shows the current results and counts answers that started or stopped matching. **Test XLSX** checks how a new export comes back into Khartoum.

- **The original calculation ran on a different day.** In **Agent → Inspect → Check a reporting date**, try the original UTC timestamp. [Compare six archived results](agent.md#check-the-original-reporting-time) at midnight and noon. This only affects the test copies.
- **Two revisions disagree.** In **Review → Compare a range…** choose an earlier file. Check the original cached answers before [explaining a changed total](agent.md#why-did-the-theater-keep-less). The contribution calculation uses fresh results from both workbooks.
- **A different month or weekday.** Open **Recheck → Date & region…**. If the author meant 3 August by `03/08`, choose **Day first**. If `TEXT` should return `enero` for January, choose **Español**. Click **Preview matches** to recalculate a copy. **Cancel** discards the preview. **Recalculate** applies the chosen settings in one undoable step and returns to the report. Confirm the interpretation with the author. A higher match count alone cannot establish the right date.
- **A missing source.** Open **Workbook links…**, review the available options and [supply a source](excel.md#refresh-a-range-from-another-workbook). Return to **Recheck**. A saved snapshot is a historical value. A source you choose today can be newer than the saved answer.
- **Text that looks identical.** A dot marks each trailing space in the comparison. A number stored as text appears in quotes. The tool preserves the original strings and reports these differences.
- **A formula replaced by a value.** Recheck flags the loss even when the number itself stayed the same. Click a location to inspect the cell. Use **Add report sheet** to keep a copy of the listed changes. That sheet becomes part of the workbook.

Recheck uses readable formula addresses that had saved answers when the file opened. The original sheet name and address have to match. Reordering tabs is fine. Renaming a sheet, inserting rows or sorting a range may change what the comparison means. Hidden sheets and concealed or unselectable cells are omitted. The list shows up to 500 changes, while the counts include the entire checked set. The comparison stays in this session. To start over, reopen the original Excel file.

## Choose an exchange format

| Task | Format | What travels |
|---|---|---|
| Continue editing in Khartoum | `.khartoum` | The workbook, scripts and local settings. A portable HTML copy also contains a runnable application. Share only data you intend to distribute. |
| Exchange a working sheet | `.xlsx` or `.xltx` | Supported formulas, tables, formatting, charts, controls and print settings. The template opens as a new copy. Check formulas that need a newer Excel release. |
| [Transfer local Power Query steps](excel.md#send-refreshable-steps-to-excel) | **Excel with Power Query…** | A new XLSX with generated M, local connections and result tables for selected queries. Refresh on open is disabled. Review the generated section and test a copy before use. |
| Open a macro-enabled workbook | `.xlsm` or `.xltm` | Worksheet data and supported workbook features. VBA and Excel 4 macro projects do not run or survive re-export. Keep the source. |
| Convert an older workbook | `.xlsb`, `.xls`, `.xlt`, SpreadsheetML 2003, `.ods`, `.ots` or `.fods` | A local worker converts supported cells, formulas and formatting. Check dates, formulas, layouts and drawings. The converted copy can be saved as XLSX. |
| [Copy a formatted range](excel.md#paste-a-formatted-range-from-another-spreadsheet) | HTML table and plain text | Results and common styles. Browser permissions and source metadata affect the available formats. Incoming table formulas require review. |
| Share a fixed result | Values-only XLSX, CSV, TSV or PDF | Values-only XLSX removes live formulas. CSV and TSV export one sheet. PDF uses the page preview and print settings. |

Excel and OpenDocument imports accept files up to 64 MiB. The direct XLSX reader accepts up to 1,024 sheets and 1,500,000 stored cells per sheet. The worksheet address space ends at `XFD1048576`. A large address space does not imply enough memory for a dense sheet. Many interactive operations work on blocks up to 250,000 cells.

## Where behavior can differ

- **Formulas.** There are 525 names in the native evaluator, including aliases. Worksheet helpers bring the picker to 538 distinct names. Nine entity methods use dot syntax, such as `A1.GetFields()`. Name coverage alone says little about optional arguments, errors, numerical methods, implicit intersection or spill behavior. Legacy DLL functions `CALL` and `REGISTER.ID` are unavailable. Choose a [formula language and separators](formula-language.md) for worksheet entry. Macros use standard English names and comma separators.
- **Nested formulas.** [Excel permits 64 levels of nested functions](https://support.microsoft.com/en-us/excel/use-nested-functions-in-an-excel-formula). Khartoum checks `IF`, `SUM`, `ABS` and `LET` at that depth in the browser and terminal. Its depth guard also counts internal evaluation steps. A complex or recursive `LAMBDA` can reach `#DEPTH!` sooner. Split the calculation into helper cells to reduce nesting. Long chains across cells calculate in stages and retain their cycle checks. Tests cover a 4,000-cell forward chain in Chromium, Firefox and WebKit.
- **Text positions.** [Preview the workbook's compatibility version](excel.md#check-text-results-before-changing-excel-versions) when importing text formulas. Version 1 counts UTF-16 units. Version 2 counts a surrogate pair as one character. A slice that splits the pair shows `�` but keeps the original unit. Join both halves in order to recover the character.
- **Matching and sorting.** `UNIQUE`, exact lookups and grouping recognize canonical spellings such as precomposed and decomposed accents, and full case folds such as `Straße` and `STRASSE`. `EXACT` and displayed text preserve spelling. Sorting compares base letters before accent differences. Language-specific Windows sort orders, punctuation and wildcard matching can still differ. See [Unicode normalization](https://www.unicode.org/reports/tr15/).
- **Dates, language and numbers.** The evaluator supports both the 1900 and 1904 date systems. Date and time calculations use UTC. Ambiguous text dates, translated total labels, omitted years and volatile functions can produce different results. Double-byte text functions approximate selected East Asian encodings. Statistical and financial results can differ slightly across implementations.
- **External sources.** Formulas do not automatically fetch an external workbook. You can select a file, reconnect a local sheet or table, or explicitly use an available saved snapshot. A snapshot can be stale. A linked range exports its local values. The instructions for asking you to choose the file again are a Khartoum extension. See the [refresh walkthrough](excel.md#refresh-a-range-from-another-workbook).
- **Models and automation.** Get & Transform, local measures, imported Data Models and CUBE formulas handle subsets of Power Query, DAX and OLAP. Live provider sessions, credentials, arbitrary M programs, remote cubes, VBA and Excel add-ins have no general equivalent. Keep a Khartoum backup for scripts, query plans, embedded SQLite databases and saved service results.
- **Editing and presentation.** Chart layout, font metrics, print pagination, conditional styles and drawing placement can vary. Form controls can update linked cells. Assigned macro actions and ActiveX behavior are unavailable. Worksheet protection restricts editing and cannot encrypt the contents. Encrypted files require an unencrypted copy.
- **Analysis.** Solver supports linear, integer, binary and smooth continuous problems. A nonlinear solution can depend on the initial values. Forecast intervals, fitting choices and automatic seasonality can vary. See the [analysis](analysis.md) and [forecasting](forecasting.md) guides.

## Explore the results in a spreadsheet

The [interactive report](https://khartoum.jcgarzar.workers.dev/compatibility/) includes five views, function search and CSV downloads. Choose a bar to filter a result. The function search combines cases from all test sources. You can share a chart selection or a [single function](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/BESSELI).

Choose **Find a function → Try an example** or paste a formula such as `=IFERROR(SORT(FILTER(A2:C20,C2:C20>0)),"No sales")`. Choose one of the three names to see its cases. The report examines names locally without evaluating the formula. It ignores quoted strings and table headings, recognizes common `LET` and `LAMBDA` bindings and lists unfamiliar calls separately. A [shared link](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/SORT) includes only the selected indexed name. The test counts describe the published cases. To check your own inputs, calculate the original workbook on a copy.

Choose [Check a workbook locally](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/file) to see which functions in your file need a closer look. Select an unencrypted `.xlsx`, `.xlsm` or `.khartoum` file up to 16 MiB. Filter by **Differences** or **No scores**. Select a name to compare how often you use it with the available GRID test results. For example, `SUM(A1:A3)+SUM(B1:B3)` uses `SUM` in one definition. The bar chart still shows published test results.

The scan includes hidden cells and sheets. It counts a shared formula once and skips macros, queries, charts and defined name expressions. The file stays in your browser. **Download file counts** exports indexed names and counts only. Clear the file or close the panel to return to the full index. [See file limits and coverage](../../benchmarks/real/README.md#check-functions-in-a-local-workbook).

[Try the workbook in your browser](https://khartoum.jcgarzar.workers.dev/scorecard/). It opens on **Lookup**. Enter a function name in the gold cell. The result appears below it. Your edits stay in a separate library in this browser. To start again, choose the workbook name, **Open original snapshot…** and **Open copy**. This keeps your earlier edits in the library.

[Download the offline kit](https://khartoum.jcgarzar.workers.dev/compatibility/Khartoum-Compatibility.zip) and extract it first. Open `Report.html` for the five charts and their data files, or `Workbook.html` for an editable copy of all 12 sheets. The [checksums](https://khartoum.jcgarzar.workers.dev/compatibility/SHA256SUMS.txt) cover the ZIP and both workbook downloads.

Open [Compatibility.xlsx](../examples/Compatibility.xlsx) in Excel or Khartoum. A [Khartoum copy](../examples/Compatibility.khartoum) travels with the offline edition.

1. On **Overview**, choose **External** in `B2`. The left side shows only that group. The right side always shows the whole collection. Choose **No formulas** to see why the agreement rate is unavailable without reference answers.
2. On **Files**, filter the **Result** column to **Review**. Look at **Different** for the number of answers that changed. **Missing** counts absent reference answers. Clear the filter before switching to another group.
3. On **Recheck**, find `SB-31202`. The **Before** column looks up the original count in the `Runs` table. **After** shows the separate Spanish calendar test. **Reset** checks that undo brought back the starting count. These changes stay out of the default totals.
4. Open **Structure** to see the counts for individual XLSX properties. **Functions** compares the saved Excel environments. **Readme** includes the exact dataset, HTML and Blood engine digests.
5. Check **Excel** for GRID comparisons by test source. In `Lookup!B2`, type `XLOOKUP`, `BESSELI` or `RAND`. **Scored** excludes skipped cases. A dash in **Match rate** means there was no scored comparison. **Blood** and **Helper** show where a name is registered. **Both** means the name appears in both places. **Unlisted** marks a benchmark name outside the picker.
6. **Archive** shows the larger collection of distinct files. **Pairs** separates explanations of a changed total from proposals to reach the old total. **Investigate** counts the agent’s first leads.
7. On **Recovery**, change `B2` to **Matching originals** to see results on copies that passed the initial checks. Try **Other originals** to see why some cases get no proposed change.

For Excel and LibreOffice exchange, you can write `=Runs[@Saved]-Runs[@Matched]` in a calculated column. [Excel permits the shorter form](https://support.microsoft.com/en-us/excel/using-structured-references-with-excel-tables) inside the table. [Calc requires the table name](https://help.libreoffice.org/latest/en-GB/text/scalc/01/database_table_reference.html). Khartoum keeps the form you enter.

## Workbook checks

The [SpreadsheetBench Verified collection](https://github.com/RUCKBReasoning/SpreadsheetBench) provides completed workbooks from real spreadsheet tasks. These checks replay one completed file per task. They measure file handling and formula agreement. They do not measure task-solving ability or speed.

<!-- coverage -->

| Check | Observed result |
|---|---|
| Open original files in an offline browser | 400 of 400 opened, with 575 sheets. 22 files reported import warnings. |
| Export XLSX and reopen in Khartoum | 400 files retained sheet names and order. 41,269 formula cells retained their positions, internal formula text and calculated results. |
| Compare selected features in the original and exported XLSX files | 35 of 35 feature categories matched on all checked properties. These include merged ranges, validation rules, tables and filters. This check cannot establish visual identity. |
| Check named styles and sheet defaults in both XLSX files | 57,157 / 57,157 named styles beyond Normal, 181,517 / 181,517 cell links, 22 / 22 row links, 180,273 / 180,273 column links, 575 / 575 sheet defaults. This checks names, flags and associations. It does not compare all formatting. |
| Replace cached formula values with a unique test string | 41,268 of 41,269 calculated results were unchanged. No test string appeared as a result. A self-referencing date formula used its previous value as the starting state. |
| Remove cached formula results before opening | 41,269 of 41,269 formulas remained live. 39,189 of 41,016 available answers matched (95.55%). Another 253 cells lacked a saved answer. 272 of 292 workbooks met every check, including the presence of reference answers. |
| Recalculate the 126-file comparison set from normalized inputs | 11,682 of 11,729 reference results matched. 123 of 126 files matched throughout. 90 candidate input edits were reset successfully. |
| Reopen the same 126 Excel files with cached answers removed | 11,684 of 11,729 reference results matched. 124 of 126 files matched throughout. This import retains Excel formula metadata. |

<!-- /coverage -->

The two formula populations overlap. Do not add their counts. The checks use English and month-first dates consistently. Text, booleans and error codes must match exactly. A numeric comparison passes when `abs(a-b) <= 1e-9 × max(1, abs(a), abs(b))`. Reference answers are saved observations. Some can be stale or depend on an unavailable source, regional settings or the current date.

<!-- links -->

A separate test on 31 workbooks with external sources, volatile expressions or missing values matched 10,246 of 11,962 available answers by default. Explicitly using the available saved link snapshots raised that to 10,724. The default result above excludes the 478 additional matches. A link that lacks a usable snapshot still needs its source.

<!-- /links -->

### PivotTable layouts

The [example workbook checks](../../benchmarks/real/calculated-examples.cjs) rebuilt 13 reports in four [Contextures workbooks](https://www.contextures.com/xlpivot02.html) from the source rows. Five used compact form, six used outline form and two used tabular form. All 804 compared values matched by row, column and measure. This check disregards differences in position.

A separate [layout test](../web/pivot-matrix.cjs) exercises 351 combinations through XLSX export, import and refresh. LibreOffice Calc rearranged rows in two of three multi-value reports while preserving the tested `GETPIVOTDATA` answers. Other apps can position subtotals and blank rows differently. Check the layout in your destination app before printing.

### Guided fixes on selected files

These examples explain specific differences. They use the source workbooks with their original saved answers. They leave the default results above unchanged.

<!-- actions -->

| Action | Result |
|---|---|
| Choose day-first dates in two workbooks and Spanish calendar names in one | All 3 previews agreed with the applied settings and the agent’s independent suggestions. They predicted 110 additional matches. |
| Reconnect 3 workbooks to saved link data | 478 more answers matched. These are the same 478 matches counted in the separate link test above. |
| Select an existing local table in a fourth workbook | 197 answers matched after reconnecting. |
| Inspect the 1,031 differences in a text column | Each differs only in trailing spaces. All remain differences. |

Undo restored the starting results in all 7 edited files.

<!-- /actions -->

## Formula checks against Excel results

The [CellRune conformance files](https://github.com/emulette/cellrune/tree/88666225c62fa3380691c3e699924fa934f39275/conformance) contain observations from two Excel environments and workbooks from Apache POI. The first two rows run the same 1,496 cases with Korean regional formatting. One case may check several spilled values and a required output shape.

<!-- cases -->

| Saved Excel environment | Cases matching | Output cells matching |
|---|---:|---:|
| Excel Online | 1,481 / 1,496 | 2,733 / 2,748 |
| Excel for Mac 2021 | 1,457 / 1,496 | 2,633 / 2,674 |
| Excel 2013, Apache POI formulas | 1,290 / 1,295 | 1,290 / 1,295 |
| Excel 2016, Apache POI matrices | 36 / 36 | 266 / 266 |

<!-- /cases -->

The Apache POI workbook has five older `#VALUE!` results that Khartoum does not reproduce. In GRID’s Excel for Windows run, four corresponding `AND` and `MODE` expressions match Khartoum. The fifth `SUMPRODUCT` result also agrees with Khartoum at zero, though the newer fixture spells the arguments as individual cell references and the older one as one-cell ranges. Each comparison retains its own reference values.

Every tested case retained a live formula and stable output through export and reimport. Differences include Bessel functions, complex numbers rendered as text, `XIRR`, `FORECAST.ETS` and functions unavailable in older Excel versions. The tests use recorded reference results. No live Microsoft Excel installation was used.

## Number formats

These [Apache POI examples](https://github.com/apache/poi/tree/71467e94b5b8e0d4365d71fe63848491836ef9ed/test-data/spreadsheet) contain text saved by Excel. Each test clears formula results, recalculates in Blood and compares every character, including spaces. For numeric inputs it also applies the same code through the grid's formatter. It repeats the checks after XLSX export and reimport. Three General-format inputs are logical values or text. Empty template rows are excluded.

<!-- formats -->

| Apache POI workbook | TEXT strings matching | Numeric displays matching |
|---|---:|---:|
| 59106 | 1 / 1 | 1 / 1 |
| DateFormatNumberTests | 10 / 10 | 10 / 10 |
| DateFormatTests | 45 / 45 | 45 / 45 |
| ElapsedFormatTests | 50 / 50 | 50 / 50 |
| FormatChoiceTests | 24 / 24 | 24 / 24 |
| FormatConditionTests | 33 / 33 | 33 / 33 |
| GeneralFormatTests | 70 / 70 | 67 / 67 |
| NumberFormatApproxTests | 248 / 248 | 248 / 248 |
| NumberFormatTests | 325 / 325 | 325 / 325 |
| Total | 806 / 806 | 803 / 803 |

<!-- /formats -->

This measures the text a format produces. It does not measure font widths, alignment, colors or clipping on screen. We used the files to find and fix format handling. The results cover these specific masks and inputs.

## What survives a full workbook round trip?

For a second test we used every distinct XLSX and XLSM file in the [SpreadsheetBench v0.1 archive](https://github.com/RUCKBReasoning/SpreadsheetBench/tree/49b73a94775fb489063f60ca1865e3a650079a79). We measured how well Khartoum reads, recalculates, saves and reopens the files. This collection overlaps the 400 cases above. The scores measure workbook behavior, separate from the authors’ spreadsheet task benchmark.

A Python reader extracted the answers saved in the original XML. Blood recalculated the formulas offline with the caches and iteration seeds cleared. **Exact** requires the same type and value, including the same error or identical text. For numbers we also count differences up to one billionth of the larger absolute value, with a minimum tolerance of one billionth. Both counts include all formulas with usable references, even for failed files. The last column covers only workbooks with at least one reference.

<!-- corpus -->

Khartoum opened 5,455 / 5,455 files and recalculated 5,455. 366 files raised import warnings. The originals contain 7,850 sheets. We skipped 69,572 formula cells without a usable saved value and 39,351 with direct volatile calls.

| Workbook group | Files | Exact results | Within tolerance | Files matching every available answer |
|---|---:|---:|---:|---:|
| Neither external parts nor direct volatile calls | 5,049 | 470,929 / 483,294 | 481,280 / 483,294 | 2,338 / 2,439 |
| External parts only | 238 | 124,759 / 336,562 | 125,519 / 336,562 | 131 / 189 |
| Direct volatile calls only | 138 | 8,733 / 9,661 | 8,733 / 9,661 | 40 / 70 |
| Both | 30 | 325,740 / 325,929 | 325,740 / 325,929 | 7 / 18 |
| All files | 5,455 | 930,161 / 1,155,446 | 941,272 / 1,155,446 | 2,516 / 2,716 |

Of 31,043 compared answers that were already errors, 30,285 returned the same error and 72 returned a value. Another 205,359 saved values became errors. 15 expected formulas were missing and 0 results could not be compared.

**Excel spill metadata.** 3 workbooks store a legacy `#VALUE!` result alongside a [modern spill record](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7a27b5fb-48a8-4a1c-b67a-2ca5edc07514). Khartoum returned `#SPILL!` for 63 / 63 of those formulas and identified 63 results that would extend past the grid. The totals above still use the legacy result.

**Export and reopen.** Khartoum reopened 5,455 / 5,455 exports. 5,455 workbooks retained their sheet order, formula text and locations, array dimensions and results within tolerance. 5,455 also matched exactly. Of 1,264,354 formulas, 1,264,354 retained their locations and 0 changed text. Of 9,609,742 results including literals and spills, 9,609,742 matched exactly and 9,609,742 matched within tolerance.

**Missing workbooks.** Of 268 files containing external workbook parts, 116 had stored inputs and 83 had visible linked formulas. Khartoum produced 58 previews. 2 files needed automatic recalculation. Across 55 previews with saved results, the match count rose from 238,702 to 425,694 of 445,018. 205,267 answers gained a match and 18,275 lost one. 19,206 changed answers still differed, including 18,827 saved errors that became values. 36 files gained matches overall, 12 had the same count and 7 lost matches overall. Of the 36 net gains, 6 also lost at least one match.

**Date settings.** We tried ten calendar languages in both date orders on 101 workbooks in the first group with differences. Khartoum suggested a change in 27 files and gained 1,150 matches without losing a visible match in those previews. 23 of those files then matched all visible answers. Suggested settings were DMY / en (18), MDY / es (6), MDY / sv (3).

**[Trace issues](agent.md#trace-issues).** We counted current errors and differences from saved results separately. A cell can appear in both views. Each view assigns it to one group. Shared cells have more than one observed starting point. The trace covers visible results. A missing read or an inaccessible cell can shorten a path.

| Visible results | Files checked | Files with issues traced | Traced / found | Starts | Groups | Shared cells | Partial files |
|---|---:|---:|---:|---:|---:|---:|---:|
| Current errors | 5,455 | 360 | 232,116 / 232,276 | 70,102 | 2,450 | 37,899 | 24 |
| Saved differences | 2,764 | 282 | 218,001 / 218,013 | 57,000 | 2,341 | 35,924 | 10 |

Across 5,455 files, 2,691 had no accessible set of saved formula answers. 0 error traces and 0 comparisons were declined. We replayed each nonempty trace and its first group and destination on a fresh calculation. We checked 2,471 displayed steps against actual reads or array ownership, including repeated steps. The trace identified shared numeric inputs in 24 files. These are leads for review.

**[Investigate](agent.md#investigate-a-workbook).** In a fresh session the agent chose up to eight read-only steps per file. We checked its counts against the direct traces above and required evidence for each lead. The agent took 14,601 steps. 5,427 runs completed, 28 reported limited coverage and 0 could not start. 4,890 complete runs found no lead in the visible results. A completed run can miss problems.

| First lead | Workbooks |\n|---|---:|\n| Formula input shared by errors | 24 |\n| Input shared by saved differences | 7 |\n| Spill obstruction or size | 3 |\n| Circular reference | 17 |\n| External workbook link | 70 |\n| Other formula errors | 279 |\n| Other saved differences | 165 |\n| No lead, including partial checks | 4,890 |

We allowed calendar trials in a separate run of the 101 date cases above. The agent chose to compare settings in 21 cases and obtained 12 of the 27 suggestions found by testing every eligible file. Each completed trial reproduced the direct comparison. A user can still run that check when the agent misses a clue.

**Safety check.** 268 / 268 source reviews, 101 / 101 date reviews and 5,455 / 5,455 trace reviews left the original worksheet and calculation unchanged. 0 reviews failed. These trials did not update the baseline.

<!-- /corpus -->

Saved answers can be stale. A workbook with no direct volatile calls or external workbook parts can still use missing add-ins, unavailable data or date conventions from the author’s machine. The date and source previews use visible cells and the same saved answers to find possible fixes. Verify them against your own records before applying changes. Reopening an export in Khartoum checks internal consistency. Excel may read it differently, and unsupported features can be lost. The six macro-enabled files were read with macros disabled and exported as XLSX.

## How often can Khartoum explain a change?

The [version comparison](agent.md#why-did-the-theater-keep-less) uses 1,910 pairs of related SpreadsheetBench files from 405 task families. The pairs come from 1,772 distinct files. These are input variants, answer variants and input-to-answer pairs. They have no guaranteed edit history. Each pair contributes its first differing numeric formula result by sheet name and position. A refusal stays in the denominator.

**Verified** means both workbooks returned the same number for every combination of the changed inputs and an independent calculation checked the allocation. **Fresh change** requires the two recalculated totals to differ. The saved-result comparison uses the same numeric tolerance as the archive check above. The last column counts verified comparisons that included one revised formula.

<!-- changes -->

| Files compared | Pairs | Verified | Fresh change | Fresh change and both caches match | One formula revised or replaced |
|---|---:|---:|---:|---:|---:|
| Inputs | 462 | 378 | 378 | 376 | 14 |
| Answers | 1,134 | 938 | 934 | 927 | 44 |
| Input to answer | 314 | 174 | 172 | 172 | 166 |
| All pairs | 1,910 | 1,490 | 1,484 | 1,475 | 224 |

Across 357 task families, Blood verified 5,072 combinations in both files. An independent check walked 4,748 possible orders of the changes. Both recalculated totals matched the original files exactly in 1,325 pairs and within tolerance in 1,475, including exact matches. 6 verified pairs had no fresh change.

The explanations included 109 dates and 34 times. Both saved results agreed within tolerance in 138 of those cases. In 7 pairs an upstream formula replaced a value or blank. In 11 pairs the formula was removed. Both endpoints matched within tolerance in 14 of these replacements. A pair can include both a calendar result and a replacement.

The range comparison checked a five-by-five block around the same cell. It returned 1,803 complete maps (45,075 positions) and declined 107 blocks, including any files that could not be opened. The maps found 1,236 edited inputs, 1,259 formula edits and 3,970 changed results from unchanged formulas. 1,583 target cells had a fresh numeric change and 1,555 of those agreed with both saved results within tolerance. Another 158 targets changed date or time.

1,428 pairs supported both a map and an explanation. The two tools agreed on 1,422 changed targets, including 136 dates or times, and 6 targets without a fresh change. A map requires access to the entire block. Explaining one formula requires access to its calculation path.

Of 1,484 recalculated changes, 673 had restorable numeric or logical inputs. We asked for the fewest earlier inputs that would reach or cross the earlier total, keeping the current formula or replacement entry. 661 proposals passed all 1,579 cell checks on copies. 629 needed one edit and 640 recovered the earlier total exactly. Both saved endpoints agreed within tolerance in 661 of the proposed cases.

Across 2,338 permitted combinations, 1,088 met the numerical target. Keeping the current entry put the target out of reach in 4 pairs. In 8 more, worksheet checks rejected every candidate. The benchmark leaves all source files unchanged.

Khartoum stopped the explanation on 420 pairs. The table shows the first reason for each stop.

| Reason | Pairs |
|---|---:|
| Untraceable path | 179 |
| Unsupported formula change | 68 |
| Calculation budget | 51 |
| No comparable numeric result | 45 |
| Visibility | 32 |
| Incompatible input | 29 |
| Too many inputs | 9 |
| Layout | 5 |
| Inconsistent trials | 2 |

<!-- /changes -->

The comparison tests the behavior of these workbooks. It cannot establish who edited a cell, the order in which edits were made or whether a saved value is correct.

## Can an agent find one wrong input?

[Investigate](agent.md#investigate-a-workbook) looks for errors and for results that differ from the original file. This separate [fault injection experiment](https://github.com/juancgarza/khartoum/blob/main/benchmarks/real/README.md#recover-one-altered-input) sets one shared numeric input to zero in a copy. Every selected file stays in the score, including originals with existing issues. A silent change here means differing saved answers with no error codes visible after the change.

<!-- recovery -->

| Result | All copies | Matching originals | Other originals |
|---|---:|---:|---:|
| Workbooks | 146 | 117 | 29 |
| Silent changes | 112 | 106 | 6 |
| A shared input was reported | 141 | 114 | 27 |
| The first lead was the changed cell | 138 / 146 | 114 / 117 | 24 / 29 |
| Proposed the original value in the correct cell | 114 / 146 | 114 / 117 | 0 / 29 |
| Recovered silent changes | 103 / 112 | 103 / 106 | 0 / 6 |
| Different proposals | 0 | 0 | 0 |
| No proposal | 32 | 3 | 29 |
| Proposals on completed trials without the correct candidate | 0 / 138 | 0 / 114 | 0 / 24 |

Before intervention, 23 originals showed errors and 20 had differences from stored results. These groups overlap. The matching group required comparable results, full error coverage and no pending or unavailable comparisons. Of 141 first leads, 3 could not be tested. 3 controls were also refused. Each successful proposal was checked again on a separate calculation. 11 recoveries involved a date or time input and 2 involved a single starting point with further direct reads.

<!-- /recovery -->

The investigation gets no address or expected value. Only after it ranks shared inputs does the test supply three alternatives, including the original, and two known answers from the untouched XML. The first lead gets one chance. The experiment also tries a list with the correct value withheld. These are synthetic edits to real workbooks. The numbers measure a constrained recovery task. They cannot predict the chance of finding an arbitrary mistake or the score on SpreadsheetBench's original tasks.

## GRID formula compatibility

The [GRID Spreadsheet Benchmark](https://github.com/GRID-is/spreadsheet-benchmark/tree/compatibility-v1) tests formula results against Excel. Khartoum opens the supplied workbooks offline, discards saved calculation results and calls the Blood engine. GRID's [scorer](https://github.com/GRID-is/spreadsheet-benchmark/blob/compatibility-v1/METHOD.md) checks the values and spilled ranges. The comparison uses only Excel's answers.

<!-- grid -->

We tested build `056a9a825fe1` on 2026-12-28 against saved results from Microsoft Excel 16.0 (20527) for Windows, using US English and UTC.

| Measure | Result |
|---|---:|
| Cases matching Excel | 102,169 / 102,516 (99.662%) |
| Mean of the eight suite percentages | 99.261% |
| Other results | 347 differences, 0 unsupported, 0 load or evaluation errors |
| Skipped by the benchmark | 1,241 of 103,757 |
| Workbooks | 1,783 |

### Which functions have evidence?

Each case appears once under the first name GRID lists. An agreement or difference can depend on a nested function. The two conversions `ROMAN` and `ARABIC` account for 40,531 of the 102,516 scored cases (39.54%). That gives them substantial weight in the overall percentage.

Of the 538 names in the worksheet picker, 497 have at least one scored case. 438 matched every scored case and 59 had at least one other result. 6 names had only skipped cases and 35 had no cases listed first. Names include helpers and aliases.

The table includes common lookups, arrays, two unscored examples and the six names with the most differences. **Several names** counts cases where GRID listed more than one name. The last two rows count cases without a first name or without a public function name in the GRID catalogue.

| First function | Cases | Skipped | Matched / scored | Other | Several names |
|---|---:|---:|---:|---:|---:|
| [XLOOKUP](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/XLOOKUP) | 845 | 0 | 845 / 845 | 0 | 1 |
| [VLOOKUP](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/VLOOKUP) | 416 | 0 | 416 / 416 | 0 | 51 |
| [SUM](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/SUM) | 429 | 0 | 429 / 429 | 0 | 179 |
| [FILTER](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/FILTER) | 54 | 0 | 54 / 54 | 0 | 1 |
| [SORT](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/SORT) | 46 | 0 | 45 / 46 | 1 | 7 |
| [RAND](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/RAND) | 2 | 2 | — | 0 | 0 |
| [JOIN](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/JOIN) | 0 | 0 | — | 0 | 0 |
| [BESSELI](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/BESSELI) | 474 | 0 | 353 / 474 | 121 | 0 |
| [BESSELJ](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/BESSELJ) | 474 | 0 | 433 / 474 | 41 | 0 |
| [JIS](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/JIS) | 38 | 0 | 0 / 38 | 38 | 0 |
| [EUROCONVERT](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/EUROCONVERT) | 24 | 0 | 0 / 24 | 24 | 1 |
| [SEQUENCE](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/SEQUENCE) | 82 | 1 | 74 / 81 | 7 | 9 |
| [IMPOWER](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/IMPOWER) | 38 | 0 | 33 / 38 | 5 | 0 |
| No function listed | 3,249 | 0 | 3,215 / 3,249 | 34 | 0 |
| Other names | 1,111 | 1,111 | — | 0 | 147 |

Open a name to see its individual counts. Use **Differences** to browse gaps or **No scores** to find names without a comparison. You can also type a name in `Lookup!B2` in the downloadable workbook.

<!-- /grid -->

The mean in the summary gives each test suite equal weight. The overall rate gives each scored case equal weight. We used these public tests to find and fix bugs. This measures agreement on those tests. It cannot predict how many features in a particular workbook will survive a round trip.

Examples of differences include numerical approximations in Bessel functions, the exact digits in complex numbers returned as text and functions that depend on Excel's regional settings or add-ins. See **Workbook checks** above for import, export and recalculation of larger models.

[Workbook walkthrough](excel.md) · [Analysis](analysis.md) · [Forecasting](forecasting.md)

<!-- source checkout -->

## Check several workbooks together

The source checkout and Linux package include [audit-files.cjs](../web/audit-files.cjs). It runs Khartoum in a fresh offline Chromium session for each workbook. It compares saved answers, exports an XLSX copy in memory and reopens that copy. It reads only the files you specify. It never updates an input file or runs VBA.

Use Node.js 22 and the worksheet dependencies described in [Development](../../DEVELOPMENT.md#browser-and-design-board). From the project root, try this with a new output directory.

```sh
node khartoum/web/audit-files.cjs --out checks \
  khartoum/examples/Weekend.xlsx khartoum/Formula-lab.xlsx \
  khartoum/examples/Formula-lab-values.xlsx
```

Open `checks/Checks.html` directly or `checks/Checks.xlsx` in Excel. Both include a status selector in `Summary!B2`. The same folder contains `Checks.khartoum` and `Checks.json`. Without `--out` the command writes only JSON to standard output and progress to standard error. It refuses to reuse an output directory.

- **File numbers** follow the command line. File 001 is the first argument after the options. Keep the input list nearby. The report omits file names, paths, sheet names, cell contents and individual formulas. Counts can still reveal workbook structure.
- **Matched** means all checked answers matched and the tool recorded no changes, notices, unresolved links or deferred results. **No formulas** means there was nothing to recalculate. **Review** includes differences, incomplete comparisons, held results and other notices. **Failed** identifies files that could not complete the check. A blank count means the test never reached that step.
- **Files** shows the first finding and individual counts. The saved-answer comparison and the self-check on an XLSX export cover different things. The latter includes changed inputs, array sizes and feature counts. Do not add those numbers to the original disagreement count.
- **Inventory** lists features Khartoum read. Unrecognized features can be missing from the inventory. Open the original in Khartoum to review notices, then test the output in Excel before distributing it.
- **Inputs** can be XLSX, XLTX, XLSM or XLTM up to 64 MiB each. Older and converted formats need an interactive import. Each check has a three-minute time limit. A damaged or unsupported file gets a row and the run continues.
- **Exit status** is 1 for any failure. Otherwise `--strict` returns 2 when any file needs review. The default returns 0 for a completed check even when answers differ.

## Audit or repeat the checks

The published counts are in [GRID](../../benchmarks/results/grid.json), [archive and investigations](../../benchmarks/results/corpus.json), [file pairs](../../benchmarks/results/changes.json) and [recovery](../../benchmarks/results/recovery.json). The [offline report](../../benchmarks/compatibility.html) and the two workbooks use the same inputs.

The [combined report](../../benchmarks/results/parity.json) includes the app and Wasm digests, browser version and per-file counts. The [structure checks](../../benchmarks/results/structure.json) compare selected attributes in the source and exported XML. They cannot establish visual identity. The [function results](../../benchmarks/results/functions.json) record case, spill and formula-prefix checks. Additional examples cover [Office conversions](../../benchmarks/results/office.json), [charts](../../benchmarks/results/charts.json), [models](../../benchmarks/results/models.json) and [Power Query](../../benchmarks/results/queries.json).

Follow the [reproduction instructions](../../benchmarks/real/README.md#current-compatibility-run) to verify the saved reports or run the tests from source. The [published timing study](../../benchmarks/README.md) is tied to its earlier application build. Its timings do not describe this release.
