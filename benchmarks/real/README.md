# SpreadsheetBench Verified workbook replay

The [original research](https://arxiv.org/abs/2406.14991) collects 912 spreadsheet tasks derived from Excel forum questions. Its [Verified release](https://github.com/RUCKBReasoning/SpreadsheetBench) contains an expert-annotated subset of 400 tasks. We use the completed workbook from each task to test three spreadsheet engines. The official benchmark evaluates how well a system carries out a user's instructions. This adaptation measures opening a file, agreement with saved values and calculation speed. It cannot produce an official SpreadsheetBench score.

[Results and charts](../README.md) · [Public case ledger](../results/verified.json) · [Exact source archive](https://huggingface.co/datasets/KAKA22/SpreadsheetBench/blob/ab0b742b0fc95b946f212d80ac7771b5531272e4/spreadsheetbench_verified_400.tar.gz)

## Why this dataset

The 400-file edition provides varied everyday problems, including timetables, awards, bonuses and household accounts. The [second verified edition](https://spreadsheetbench.github.io/blog/spreadsheetbench-2-verified/) focuses on 247 financial spreadsheet tasks. Its results address a different population. We kept the original 400 as one identifiable cohort.

The [Witan XLSX corpus benchmark](https://github.com/witanlabs/xlsx-corpus-bench) separates loading, saving and recalculation. We followed that distinction. Its [Excel harness](https://github.com/witanlabs/xlsx-corpus-bench/blob/main/harness/excel_truth.py) forces a new calculation in Microsoft Excel. The recalculated workbooks are [excluded from its repository](https://github.com/witanlabs/xlsx-corpus-bench/blob/main/.gitignore). Here we compare with the values in the original archive and separately check whether replacing those values affects Khartoum. The figures from the two studies are not interchangeable.

## What we kept

We select the first completed workbook in every task folder. Five folders have an unnumbered golden file. Task 42930 has a different ID in the filename. Folder IDs must match all 400 IDs in the archive's task list. Files run in ascending SHA-256 order. The pinned archive's SHA-256 is `10ef893dd29cb13ab97143ea787e68cdc9574a13873ab9a54e50b31dc03fc949`.

1. Open every original XLSX in a fresh offline Chromium page through the production importer. Start after reading the bytes and bringing up the application. Stop after synchronous XLSX decoding, loading, calculation and layout. The timer excludes file selection, disk I/O, app startup, the next paint and deferred persistence. There is one small warm-up and one observation per file with a 30-second timeout. Check the sheet count, count model formulas and errors and, where applicable, compare the results with saved values. An open file can still lose features.
2. Independently normalize the workbooks into typed literals and formulas. Preserve all tabs, coordinates, numbers including date serials, booleans and strings. Omit formatting and empty literals. Expand shared formulas with openpyxl's reference translator. Never evaluate supplied scripts or pass an XLSX file to Office automation. Mark only ordinary scalar, self-contained workbooks with a saved result for every formula as structurally eligible.
3. Give the same eligible cells to all three engines. Require that all original nonblank inputs survive with the same type and that every formula remains a formula. Store the number of matched outputs separately from the number of whole files that match. For paired load timings require every engine to match every saved result and every other engine. For edits require a changed result, the same changed positions, agreement on all edited outputs and restoration of every saved result after resetting the input.

### Structural screen

The first applicable exclusion wins. This avoids counting one workbook several times. The public ledger identifies the exact decision for each file. Formula counts are XML formula cells, including shared followers.

| First exclusion | Files |
|---|---:|
| No formula cells | 108 |
| External connections, links or macro parts | 19 |
| Volatile or linked expression | 9 |
| Structured reference or bracketed link | 10 |
| Array formula or data table | 113 |
| Array constant or semicolon | 3 |
| Missing saved result | 3 |
| Special literal such as an error constant | 2 |
| User-defined names | 7 |
| **Eligible for comparison** | **126** |

The screen is intentionally conservative. It also checks for unresolvable shared formulas, the 1904 date system and dense adapter footprints over 250,000 positions. None of those were first exclusions here. An exclusion describes this protocol, independent of which features a particular engine implements. Filters are in [prepare.py](prepare.py). They run before an engine sees a workbook.

The 126 files contain 11,729 formulas. On the timed build, 41 files did not pass the three-way agreement check. The other 85 contain 9,174 formulas. Of those, 26 have no candidate numeric edit and 14 have no changed result for the proposed edit. The remaining 45 form the paired edit group. A file can be included in the load comparison even when it offers no usable edit.

### How we picked an edit

Tokenize formulas and count explicit single-cell and rectangular A1 references to numeric literals. For a rectangle use the first numeric input in row order. Count any given input once per formula. Ignore unresolved or non-A1 tokens. Change the most frequently referenced candidate by adding one, breaking ties by tab, row and column. This is deterministic, including when a number represents a date. It is a perturbation test. It does not claim to reproduce the author's actual next edit. We found 90 numeric candidates before looking at agreement.

### What agreement means

Compare text and booleans exactly, errors by code, and numbers using `abs(a-b) <= 1e-9 * max(1, abs(a), abs(b))`. A result saved in a workbook may be stale, rounded, produced by another engine or even erroneous. There is no fresh Excel installation in this test. Agreement after edits is consensus between engines. Shared errors are possible. We report the coverage of the screen and the unshared cases to make selection effects visible. The [xlsx-corpus-bench project](https://github.com/witanlabs/xlsx-corpus-bench) discusses why fresh Excel calculations and saved values support different claims.

We examined the corpus before publishing results. An early pass exposed full-column scans of empty rows. Khartoum now accounts for empty suffixes in aggregates, supports wider lookup references and can resolve ranges ending in INDEX. The final run tests the revised application. This is a public development workload, not a held-out evaluation.

### How to audit differences

Each screened case has a `checks.overlap` entry in the [public ledger](../results/verified.json). The keys under `counts` list the engines matching the saved value in a cell. A key of `none` means no matches. `sharedOther` counts cells where all three returned pairwise equal values different from the saved one. The comparison uses the same number tolerance, error codes and type checks as the screen. For formulas that differ in Khartoum, `khartoumFunctions` lists recognized built-in function names outside quoted strings. That list describes a formula's contents and cannot establish the origin of an error. This analysis occurs after case selection. It has no effect on the inclusion of any timing.

## Timing protocol

All adapters prepare API-specific representations and initialize an empty workbook with its tabs before timing. The timer starts with the first input write and ends on the first result read after calculation. Edit time starts with the input update and includes the first changed result read. An edit targets the same coordinate in every engine. All formula results, including resets, are checked outside the timer on every trial. A timed disagreement aborts the run.

* Khartoum uses the worksheet's Blood Wasm and JavaScript model in Node. It loads sparse inputs, calls the normal evaluator and applies the normal incremental edit path.
* HyperFormula uses its JavaScript API with evaluation suspended for bulk sheet insertion. Evaluation resumes before reading a result. Edits use a single cell update.
* LibreOffice Calc runs as an independent headless process through a private local UNO pipe. It uses [XCellRangeFormula](https://api.libreoffice.org/docs/idl/ref/interfacecom_1_1sun_1_1star_1_1sheet_1_1XCellRangeFormula.html) for rectangular cell insertion. The adapter translates Excel sheet and argument separators outside quoted strings and sets logical formats for boolean literals. The timed path includes transport, any document bookkeeping and the result read. The two Node adapters run in-process.

These are API latencies. They include different overheads. In particular a local process boundary can dominate a tiny edit. The comparison excludes XLSX decoding and rendering. Full-sheet transfers can also penalize sparse ranges on rectangular APIs. Very small differences may vary by runtime, processor load or cache state.

Three consecutive measurement blocks rotate engine order so that each engine goes first, second and third once. For each engine and file, a block uses one discarded warm-up and nine independent fresh workbooks. Each timed load has at most one timed edit. The reset is excluded. Combine all 27 measurements per file without outlier removal. Take the median within each file. The headline median and nearest-rank p95 are then across those per-file medians, with equal weight per workbook. In a single case view the percentile is over its 27 trials. The optional sum of medians is a sum, not an elapsed batch time. The first block preceded the decision to run two additional blocks after a slow group of synthetic trials. All three are retained.


## Current compatibility run

Run this separately from the published timings. The [parity runner](parity.cjs) uses the installed offline build. It verifies that its embedded Blood evaluator agrees with the local module. Its public outputs contain aggregate comparisons and identifiers, with the anonymized case counts in [parity.json](../results/parity.json). Keep all raw files and detailed debugging output private.

### Check an existing report

Use a clean checkout with the committed `khartoum/Khartoum.html`. The report is tied to the bytes of the app and the engine it contains. A fresh Blood compilation can produce different bytes. [Compare two builds](../../DEVELOPMENT.md#verify-the-published-build) separately.

Install the worksheet and agent dependencies with `npm --prefix ../khartoum/web ci` and `npm --prefix ../khartoum/agent ci` from `benchmarks`. In that directory run `npm ci` and `npm test`. This verifies the recorded timing files and the installed app against the current compatibility results. It does not need an Office installation, the original workbooks or an internet connection after installation.

### Explore the results offline

For a complete offline copy, extract the [ZIP](https://khartoum.jcgarzar.workers.dev/compatibility/Khartoum-Compatibility.zip) and open `Report.html`. It contains the corresponding worksheet, workbook downloads and result files. To use just the charts, save [compatibility.html](../compatibility.html) and open it locally. The five views read the embedded counts. Copy a chart link or use [function search](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/XLOOKUP) for a direct link to one name. A copied link points to the public report. The search field stays local. Only a name from the index can appear in a function link.

In **Find a function**, enter a name or paste a nested formula up to 8,192 characters. [The scanner](compatibility/scanner.cjs) uses the worksheet’s identifier and structured reference code. It lists distinct calls in order of appearance and recognizes named callbacks in supported positions. Names local to `LET` or `LAMBDA`, literal strings and table headings generally stay out of the list. Workbook-specific functions, localized names and unsupported syntax may require manual inspection. The report does not execute or upload formulas. **Copy function link** uses only a name already in the index.

`npm run compatibility` builds that file from [verified results](compatibility-data.cjs). `npm run check:compatibility` tests the charts, links, keyboard controls, filters and CSV exports in Chromium. For the three-browser check install Playwright Chromium, Firefox and WebKit under `khartoum/web` and run `node real/compatibility/check.cjs chromium firefox webkit` from `benchmarks`. The report must make zero network requests while running these checks.

### Check functions in a local workbook

Open [Find a function → Check a workbook locally](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/file). The [reader](compatibility/workbook.js) accepts unencrypted XLSX and XLSM worksheets and version 2 Khartoum files up to 16 MiB. It runs in the report, including in the extracted kit. It neither evaluates functions nor follows external links. The formulas, filename, tab names and custom identifiers stay out of links and CSV files. **Download file counts** exports all indexed names present in the file and their counts, even when a filter is active.

- Count nonempty cell formula definitions on all worksheets including hidden and filtered cells. For a shared or array formula in Excel only the stored expression counts. Empty shared copies, formula caches, names, data validation, charts, query steps and macros are outside the scan.
- Count each function name once per definition. One formula can contribute to several names. Search sorts the file by frequency. Unlisted calls can be custom functions. A recognized name can have no scored cases. For comparison with saved results, use [Check your own workbook](../../khartoum/docs/compatibility.md#check-your-own-workbook).
- The reader accepts up to 512 worksheets, 250,000 definitions, 32,768 characters per definition and 4,096 distinct names outside the index. Only the workbook, its relationships and standard worksheet XML under `xl/worksheets/` are unpacked. Those parts may use up to 32 MiB combined and 20 MiB each. If a limit is exceeded the reader discards the partial counts.

To audit the file reader across the full archive, prepare the [5,455 workbooks](#all-5455-distinct-spreadsheetbench-workbooks) with `corpus.py` and run `npm run check:inventory`. This opens the report offline in Chromium and verifies each file’s hash. It compares the number of sheets and formula tags in each workbook with Python’s independent XML counts. Definitions, shared copies and empty tags all contribute to that total. This checks the scan’s coverage. It doesn’t establish that every function call was recognized or that a formula will calculate correctly.

The counts agreed in all 5,455 files, across 7,850 worksheets including 126 hidden sheets. The reader found 781,783 definitions and 482,571 shared copies. Together they account for the 1,264,354 formulas in the round trip. The XML also contained 15 other empty formula tags. Of the definitions, 701,988 included calls. In 24 files the scanner found names outside the index.

### Open the results in Excel

[Open the working sheet](https://khartoum.jcgarzar.workers.dev/scorecard/) to try `Lookup!B2` in your browser. Download [Compatibility.xlsx](../../khartoum/examples/Compatibility.xlsx) or the [native workbook](../../khartoum/examples/Compatibility.khartoum) to start on **Overview**. Use `Overview!B2` to choose a group. The `Runs` table on **Files** contains the task IDs and check counts. It omits the source workbooks' original formulas and cell contents. In the 12-sheet workbook, enter a name in `Lookup!B2` to check scored and skipped cases or use `Recovery!B2` to isolate originals that passed every initial check.

With the worksheet dependencies installed, `npm run check:scorecard` checks the included copies against the results. To rebuild both examples, run `npm run scorecard` in `benchmarks`. Chromium runs offline, changes the group in the native workbook, reopens the XLSX, tries every group again and tests the portable HTML at phone width. ExcelJS checks the labels and counts, formula text, cached results, selectors, file IDs and build fingerprints. The script writes `release/Khartoum-Compatibility` in HTML, XLSX, PDF and Khartoum formats.

For an independent calculation, use a Python installation with LibreOffice's UNO bindings. Run `python3 real/audit-workbook.py --compatibility` from `benchmarks`. It recalculates the entire exported XLSX in a temporary Calc profile and checks the 11 file groups, three recovery groups and function lookups, including names without scores. Without the flag the script still checks the original timing workbook.

### Regenerate the evidence

Start in `benchmarks`. Use Node 22, Playwright Chromium and Python 3.12. Build [the workbook](../../DEVELOPMENT.md#build) first if you have changed it. Save any results you want to compare before regenerating. First regenerate the file and feature checks, then the complete workbook archive, comparisons and recovery trials. The GRID run uses Node 24.

```sh
npm ci
npm --prefix ../khartoum/web ci
npm --prefix ../khartoum/agent ci
(cd ../khartoum/web && npx --no-install playwright-core install chromium)
python3 -m venv .out/verify-env
. .out/verify-env/bin/activate
python3 -m pip install openpyxl==3.1.5 xlrd==2.0.2
python3 real/prepare.py
npm run parity -- --download
export KH_CORPUS="$PWD/.out/corpus"
export TZ=UTC LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
npm run corpus
npm run changes
npm run recovery
```

Run the [full GRID replay](#excel-formula-replay-with-grid) against the same offline HTML. Return to `benchmarks` with Node 22 and run these commands once all reports are complete.

```sh
npm run docs
npm run compatibility
npm run scorecard
npm test
npm run check:compatibility
npm run check:inventory
```

`prepare.py` accepts an optional path to the pinned Verified archive. The `--download` switch retrieves missing public feature fixtures. The runners verify file digests before use. Some source sites may be unavailable. Keep previously verified inputs in `.out` to rerun `npm run parity` without this switch. If your Chromium or Python installation is elsewhere, set `CHROME` or `PYTHON`. Leave `COUNT` and `START` unset. Use a quiet machine and keep `Khartoum.html` unchanged during the run.

| Stage | What runs |
|---|---|
| `npm run parity -- imports` | Fresh offline imports, workbook export and reopen, replacement of cached answers in separate source copies and a structural comparison of XLSX parts. |
| `npm run parity -- recalculate` | Normalized model replay on 126 files, plus offline imports after removing formula caches and array children. Checks the 135 additional screened-out files, 31 remaining files and all 292 formula workbooks. Also tries available external-link snapshots in a separate run and checks eight troubleshooting examples. |
| `npm run parity -- fixtures --download` | Hash-pinned teaching examples, authored Excel files and formula conformance cases. Writes feature results. Omit `--download` after caching the files. |
| `npm run parity -- summary` | Cross-checks the dataset and app digests, overlaps between runs and totals. Writes the current combined report. |

You can repeat one stage after a failed download, then run **summary** once all stages are complete. After a change to the installed build rerun every stage. The [checker](check-parity.cjs) rejects mixed app or engine versions and inconsistent cohorts.

The [guide checker](guide.cjs) verifies the current results in the [compatibility guide](../../khartoum/docs/compatibility.md). From `benchmarks`, run `npm run docs` after regenerating the reports. The task updates only the marked sections. Regenerating these counts leaves the historical measurements intact.

The [number format checks](number-examples.cjs) open nine [Apache POI files](https://github.com/apache/poi/tree/71467e94b5b8e0d4365d71fe63848491836ef9ed/test-data/spreadsheet) with nonempty `TEXT` answers in column A. Set `NUMBER_FILES` or run `node real/number-examples.cjs --download` for the pinned copies. Compare strings exactly. The grid test formats the same numeric input with the same mask through `renderedValue` and the display separator rules. Both paths use Blood. The independent reference is the string Excel saved. The test clears the formula caches before both calculations and checks formula text is still live, input types and values are stable, and the same masks are used. `--verbose` shows the addresses of discrepancies. It includes the exponential formats from `NumberFormatApproxTests.xlsx` without an approximation allowance. The legacy `DateTimeToNumberTestCases.xls` file is checked separately with the other Office imports.

The [Power Query checks](query-examples.cjs) inspect 72 definitions in 16 hash-pinned [Apress chapter workbooks](https://github.com/Apress/power-query-for-power-bi-excel/tree/23c7846b6ec08d98f9ec42b089663fd6e8acc401). The checks count the plans supported by Khartoum, calculate each locally, translate each back to M, parse and calculate it again, and replay it after an XLSX round trip. A separate comparison checks the original saved results at their exact cell positions. In the chapter 8 Tables workbook two rows of a classification query trade places on refresh. Its final step has no explicit sort. The four changed positions stay in the difference count. The harness also checks every complete row, including duplicate multiplicities, and requires the original order to survive export before refresh. SQL and web connectors are never contacted. A plan without a saved reference has a consistency check only.

The [exercise checks](query-exercises.cjs) cover the 12 [Power Query solution workbooks](https://github.com/summerofgeorge/olt-intro-to-excel-power-query/tree/d552882630cb524c7ed45916f668362a041aecce) under 1,000,000 bytes that use only workbook-local inputs. Four other solutions under that size need external sources. The exercise set has 24 definitions and 12 linked outputs. The 24 plans calculate 36,461 cells including intermediate results. Only the **21,722** saved result cells have a reference. Khartoum matches **21,704** in position on the first run and after each round trip. Four regions in `Exercise20` change order after grouping, and five employees in `Exercise105` change order after joining. Neither query sorts the final output. Microsoft documents [ordering through groups and joins](https://learn.microsoft.com/en-us/power-query/common-issues). The 18 differing positions count as misses even though all nine rows match elsewhere.

The [file reconnection checks](query-files.cjs) use four workbooks from [Apress’s data mashup examples](https://github.com/Apress/data-mash-w-microsoft-excel-using-power-query-and-m/tree/419f75fe569548122c808164a0f5fc26570be749) and the two [CSV append solutions](https://github.com/summerofgeorge/olt-intro-to-excel-power-query/tree/d552882630cb524c7ed45916f668362a041aecce/6-transforming-columns-ii/6-b-appending-tables). Chapter 7 duplicates chapter 6 exactly, so it is excluded. Seven local inputs are pinned separately, including a workbook that is also a test case. The harness supplies those bytes explicitly with no network access in the worksheet. It checks preview, approval without changing a cell, snapshot replay in a fresh Khartoum workbook and conversion to editable inputs before both Excel export paths. Of the 31 original definitions, 25 can run with the selected inputs. The six unsupported definitions are in the parameter example. The 25 plans return 211,351 cells, including intermediates. The 22 linked tables match all 129,400 saved result positions, including 4,034 explicit empty text cells in the Hall of Fame notes. The two folder examples are outside this test. Keep files under `.out/query-files` or set `QUERY_FILE_INPUTS`.

All three checks compare typed values. Numeric dates, times and numbers use an absolute difference below `1e-11 × max(1, |a|, |b|)`. When positions differ, the harness requires a one-to-one match of entire rows. If exact row multisets differ, it tries a bounded matching pass with the same numeric tolerance. Remaining value, column or row-count differences fail the check. The exercise files live under `.out/query-exercises` or `QUERY_EXERCISES`. Like the chapter files, only the filenames, hashes and measurements are distributed.

The second export path writes a fresh [MS-QDEFF](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-qdeff/27b1dd1e-7de8-45d9-9c84-dfcc7a802e37) package. It exports supported plans and uses the native M reader on reopen. It also compares their refreshed rows to the first run. To inspect the generated XLSX copies locally with a second reader, use a test environment with `pyOpenVBA==6.6.1`, then run the following in `benchmarks`. The optional files contain workbook data. Only counts belong in the public receipt.

```sh
QUERY_BOOKS_OUT=.out/power-books node real/query-examples.cjs --download
QUERY_BOOKS_OUT=.out/power-books node real/query-exercises.cjs --download
QUERY_BOOKS_OUT=.out/power-books node real/query-files.cjs --download
python3 real/read-queries.py .out/power-books/*.xlsx
```

Use `QUERY_SYNTAX_OUT=.out/programs` with `--verbose` to inspect individual generated M programs. A syntax check with Microsoft’s `@microsoft/powerquery-parser` and a schema check with the Open XML SDK are separate from the offline run. These checks do not exercise a refresh in desktop Excel.

The [Recheck examples](recheck.cjs) open eight selected original files. Three try explicit calendar or date settings, three use available saved links, one supplies a local table and one checks that differences in trailing spaces are reported. For each regional example, `check_excel` independently compares 20 settings using only visible cells. Its recommendation must agree with the setting specified in advance. The preview and applied counts must agree. Undo must restore every starting count. The combined report stores these tests under `rechecks`. Keep them separate from the uniform recalculation results. Reconnecting sources and changing settings are user actions.

The normalized test uses the historical structural screen and counts an edit only if the original inputs can be restored. Imported recalculation uses English calendar labels and month-first dates throughout. Text, including whitespace, and error codes compare exactly. Matching numeric types allow an absolute difference up to `1e-9 × max(1, |a|, |b|)`. An empty string is a saved answer. Missing caches cannot supply an expected value. A fully matching workbook needs every source formula present and matched, plus the right array dimensions. The [cohort definitions](cohorts.cjs) count a file with any missing answers outside the fully matched group.

`extended.cjs --all` strips the original formula results in memory. `retention.cjs --current` uses a different control, replacing the same saved results with a text marker. Iterative cells can start from a saved value. A changed result, a retained marker and a pending manual calculation are separate counters. **Reopen stability** compares Khartoum with itself. **Agreement** compares its freshly computed answers with the original saved results. The [structural checks](structure.cjs) inspect particular XLSX attributes and coordinates. For named styles they compare the names beyond Normal, built-in IDs and hidden flags. They resolve `xfId` to compare links by sheet, cell, row or column and style name. Grid defaults cover the sheet’s default row height, default and base column widths and custom height flag. A match does not establish identical rendering or compare every style property. None of these checks runs desktop Excel or grades an agent's ability to solve a SpreadsheetBench task.

### All 5,455 distinct SpreadsheetBench workbooks

Use this run to separate three questions. Can the worksheet open and recalculate the files? Does it agree with the answers stored in their XML? Can it save and reopen its own work without changing formulas or results? [The aggregate report](../results/corpus.json) also measures three optional reviews on copies. The baseline is independent of those reviews. This is a fidelity test using existing files, separate from solving the original forum tasks or timing the Verified subset.

The inputs are the [SpreadsheetBench v0.1 archive](https://github.com/RUCKBReasoning/SpreadsheetBench/tree/49b73a94775fb489063f60ca1865e3a650079a79) and the [Witan file list and exclusions](https://github.com/witanlabs/xlsx-corpus-bench/tree/e4198c6e2629e4924260eb925408f7d5109a927a/results-sb). [corpus.py](corpus.py) checks all three SHA-256 digests, ignores duplicate bytes and uses only the Office XML in each workbook. Of 5,455 distinct inputs, 5,452 match the manifest by hash. Three files for task 54590 have different bytes at the listed paths. We keep the archive versions. The `common` section uses the 5,423 identical files outside Witan’s 29 exclusions. We use their list for coverage. All reference values come from the downloaded workbook XML and can be out of date. For results from a known Excel build see the separate GRID test below.

Start in `benchmarks` with Python 3, Node, the worksheet dependencies, the built offline HTML and Playwright Chromium available. Keep the worksheet unchanged throughout the run. The preparation step downloads the 92 MiB archive and pinned manifests. For an offline rerun place `sb.tar.gz`, `manifest.jsonl` and `excel-truth-skips.jsonl` in the chosen directory beforehand.

```sh
export KH_CORPUS="$PWD/.out/corpus"
export TZ=UTC LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
npm run corpus
npm run check:corpus
```

[corpus.mjs](corpus.mjs) runs Chromium offline, checks each source and answer file by digest, clears stored formula results and circular calculation seeds and uses a fixed clock. A fresh browser starts after each 100 files or on a timeout. Workbooks have 120 seconds for the two calculations and export, or 180 seconds per separate review. A failure stays in the denominator. Repeat the command to resume a stopped run on the same build. Choose a new `KH_CORPUS` directory for changed inputs, adapters, browser or app. The local files include original worksheet data. Do not publish that directory.

- **Spill error records.** A modern Excel error can have two answers in the file. Keep the raw fallback in the original score. In a separate count, `python3 real/corpus.py --spill-records` follows each formula's `vm` index through value metadata to an `_error` record. It checks the named `errorType` field for [Microsoft's spill code 8](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7a27b5fb-48a8-4a1c-b67a-2ca5edc07514). This check uses the pinned files and references. Only the offline comparison sees the selected addresses. A result counts as a match if the recalculated formula returns `#SPILL!`. A second counter tests whether the calculated rectangle would cross an edge. Both counts are supplemental.
- **Original calculations.** Compare typed results at each worksheet name and cell with a saved formula answer. Keep exact typed equality and the worksheet comparison with absolute error at most `1e-9 × max(1, |x|, |y|)` separate. Equal error codes count as matches. We skip formula cells without a usable numeric, Boolean, error or string answer. We also skip direct `NOW`, `TODAY`, `RAND`, `RANDBETWEEN` and `RANDARRAY` calls and their shared formulas. Dependent cells remain in the comparison. An external workbook part is a flag for the file, even if no cell references it.
- **Round trip.** Write XLSX and reopen it in Khartoum. Compare sheet order and names, internal formula locations and text, spill and legacy array dimensions and typed cell results including literals. The run does not execute VBA or measure Excel’s ability to render an export. The feature-specific checks above cover separate issues such as formatting and charts.
- **Saved inputs.** Run `check_links` on every workbook with an external workbook part, then `preview_links` with a separate grant when the inventory finds visible links. Only referenced data inside the same file is eligible. The comparison covers every visible saved formula anchor the worksheet can compare, including indirect effects. Count gains, lost matches and saved errors replaced by values separately. At the file level, compare totals before and after. A preview can gain matches overall while losing an individual match. Count those files in both the net gains and the files with any loss. A changed error can signal a stale or incomplete source. Manual calculation and other blocked previews remain visible in the report.
- **Date conventions.** For every recalculated workbook with a difference, no external workbook part and no detected direct volatile call, compare both date orders across ten calendar languages using `check_excel`. The unchanged setting is a control. A suggestion must improve matches without losing one and pass visibility, stability and tie checks. These trials use the saved answers to choose a setting. They do not independently validate it.
- **Trace issues.** Run `--issues` on all files. Check current errors against `error_cells` and saved differences against `check_excel`. Both use the visible, granted sheets. A saved error can still match. A number can disagree with its cache even when there are no errors. The saved view includes available visible anchors at the test clock. Its population differs from the independent Python reference set.
- **Investigate.** Open a fresh session on the same workbook and let the Blood policy select up to eight reads. Grant only the five investigation tools and formula access. Supply no target cell, candidate values or edits. Check the error and difference counts against the direct traces. A path must reach the result the agent picked. A lead must have supporting evidence, for example a confirmed obstruction, a dependency loop or multiple formulas using one input. Count complete, limited and blocked runs separately. Keep only fixed categories and counts. A file without a lead can still have problems.
- **Check date selection.** Separately, enable optional date trials for the same files used in the date comparison. Check every attempted trial that returned an answer against all 20 settings. Count how many direct suggestions the investigator found using clues from the visible formula sample. A setting that reproduces a cache can still be wrong for the source data.
- **Check the path.** For every nonempty trace, ask for up to eight groups and the first eight members of the largest group. Request up to eight starting points reaching the end of its example path. Repeat all three calls on a fresh calculation with read logging and no reused graph. Require identical results, check each displayed cell against its issue population and test every adjacent pair against recorded rectangles or array ownership. Exclude the gap in a clipped path. Each displayed step counts, including repeated steps. Reject a changed workbook. The local receipt has counts, statuses and a file digest. Addresses, values and formula text stay inside the browser. A declined trace stays in the count of found issues. Failures appear separately. These checks verify calculation reads. They cannot establish why someone entered a value.

[corpus-score.mjs](corpus-score.mjs) verifies the source index, ordered membership, browser and build fingerprints, date selection and score accounting. Only aggregate counts, configuration and digests enter the release. For a small diagnostic use `KH_CORPUS_LIMIT=15 node real/corpus.mjs --diagnostic` after preparation. Diagnostic or partial reports cannot replace the release receipt.

### Paired workbook explanations and change maps

This checks `explain_change`, `compare_range` and `preview_restore` with a separate Node reader. It uses the same [pinned archive and references](corpus.py) as the preceding replay. The [public summary](../results/changes.json) records counts, versions and digests. No source workbooks, sheet names, amounts or addresses enter that summary.

1. [Select the pairs](change-cases.mjs) from exact digest matches in the Witan manifest. Use non-macro XLSX files with at least one usable reference. In each task family, compare every pair of input variants and every pair of answer variants in lexical variant order. Also compare each input to the answer for that same variant.
2. Match numeric formula caches by lowercase sheet name and row-major address. Choose the first common position in that order for which the absolute difference exceeds `1e-10 × max(1, |a|, |b|)`. This gives 1,910 pairs from 1,772 files and 405 task families. Some files contribute to several pairs. There is no search for a cell the engine can handle.
3. [Open both originals](change-replay.mjs) with a fixed clock and permission to inspect formulas and run the comparison, restoration, input preview and cell check tools. Allow date and time results, and up to one formula revision, including one upstream formula replaced by a constant or blank or the reverse. [Read the original XML](change-source.py) to check the calendar system and which side actually contains a formula at a reported replacement. A failed check, timeout or refusal stays in the denominator. A temporary worker reuses compiled code for up to 40 pairs, with separate evaluator state per pair and a four-minute wall limit per pair.
4. [Check every order](change-proof.mjs) independently in JavaScript. Compare the two results for each combination and validate paths, shares, extrema, single changes, single reversals and totals. Use the original caches separately to count exact numeric matches and differences no larger than `1e-9 × max(1, |a|, |b|)`. A zero net change after recalculation is counted separately.
5. [Map an independent five-by-five window](change-map.mjs) centered on the target, moving the whole rectangle inward at worksheet edges. Use the same sheet and addresses on both sides. Ask twice, once with values and once without. Require consistent counts, typed flags, addresses in row-major order, no extra fields on the redacted answer and matching target values when both tools succeed. Count ordinary numeric changes, date and time changes, and edits that leave the target value unchanged separately. For dates and times verify the original serial days in the explanation while requiring the map to withhold the raw calendar values. A blocked neighbor can prevent a map even if the selected result can be explained. A change map can locate a difference when the explanation cannot follow every path.
6. [Rank potential restorations](change-target.mjs) when a verified result changed and the changed inputs can all be restored as numeric or logical literals. Keep the current formula or replacement entry. Require a result at least as high as the earlier result if the total fell, or at most the earlier result if it rose. Independently enumerate candidates in JavaScript, ranking them by edit count, absolute distance from the goal, then decreasing trial number. Recheck any skipped candidates. Validate the exact proposed edits and checks, run those checks against the original and the trial, then read the original again. Count a proposal only if the trial passes every assertion and introduces no new visible errors. This tests a constrained numerical goal. The appropriate business decision is a separate question.
7. [Verify the complete receipt](change-score.mjs). The selected pair list, adapter, reader, Wasm and local replay log have separate digests. A partial run or an internal failure cannot replace the report. This measures explanations on related documents. It does not score task answers or establish that one variant was created by editing the other.

Start in `benchmarks` after building the local app and installing the worksheet and agent packages. Run `python3 real/corpus.py` once if the corpus is missing. `npm run changes` prepares the agent, resumes the local log and generates the report. `npm run check:changes` checks the proof tests and aggregate report without reading the corpus. To start over after changing the reader, run `node real/change-replay.mjs` with no arguments after rebuilding the agent. `--sample` runs a small diagnostic selection without writing results.

### Recover one altered input

The [recovery receipt](../results/recovery.json) measures a separate task on the pinned, hash-matched files. A synthetic mistake gives us a known answer even if the original workbook already has errors. The agent must find an address from what it can observe. It must then decide whether a short list of known alternatives can restore the saved answers. This is a constrained diagnostic, separate from the spreadsheet task prompts, Excel parity and engine timing.

1. [Select from XML](recovery_cases.py) without opening the files in Khartoum. Skip macros and require stored references. In visible worksheet order, then row-major cell order, choose a nonzero numeric literal referenced directly by at least two local arithmetic formulas with finite nonzero numeric caches. Use a lexical subset of scalar A1 arithmetic, excluding functions, ranges, cross-sheet references and array definitions. Skip hidden rows and columns and protected sheets. Keep one case per file and the first two eligible outputs. Pin the ordered selection of 146 workbook hashes and positions.
2. Replace only the literal's `<v>` contents with zero in a temporary copy. Keep all original formulas, expected answers and other workbook parts. [Open each version independently](recovery-replay.mjs) with the same clock and no network. A digest mismatch, timeout or verification failure invalidates the run.
3. [Investigate both files](recovery-proof.mjs) without target, candidates or expected results. Check observed counts against direct error, link and saved-result queries. Rank up to eight shared inputs in the trace of saved differences. Score the first lead. No retry with another address. A starting formula plus another direct read on the same calculation chain can qualify. Range membership alone cannot.
4. Test one half, one and one and a half times the original value, rotating the order by case number. Use Excel serial days with the reported date system for date and time inputs. Supply the two original cached results with absolute tolerances of `1e-9 × max(1, |expected|)`. The benchmark supplies these alternatives and checks. The agent never infers the missing number on its own. Repeat with only the two wrong alternatives.
5. Independently preview individual values and check the proposal on a fresh calculation. A successful recovery must identify the original cell and numeric value, clear every visible error, restore all comparable visible saved results and meet both checkpoints. A repeat investigation must reproduce the unchanged report. A different proposal is a separate failure, even if it satisfies the visible checks. A control proposal counts as a false positive.
6. [Validate and aggregate](recovery-score.mjs) all cases. Split out originals with matching checked results, no visible errors, an available full error scan and no held or unavailable Excel comparisons. The other group can include blocked or incomplete calculations. Related files often share templates. This selection is deliberately limited to shared numeric inputs and is unsuitable for general agent accuracy claims.

Run `npm run recovery` in `benchmarks` with the installed workbook, agent dependencies and prepared corpus. Use `npm run check:recovery` to check the aggregate and its scoring rules without the source files. The public result omits workbook names, addresses, candidate values and per-file responses.

### Recalculate repeated selections

Six files in the pinned archive share a layout of two worksheets and 628 stored cells. They use `SMALL(IF(…,ROW(…)),k)` to return successive matches from 70,000-row ranges. After `python3 real/corpus.py`, run `npm run bench:orders` in `benchmarks`. To compare two trusted local builds, use `npm run bench:orders -- --compare-app /path/to/earlier/Khartoum.html`. The first column is the earlier build. The second is the current build. `KH_TEST_HTML` changes the current build.

[The benchmark](order-statistics.mjs) checks file digests, launches offline Chromium, imports each workbook once and clears stored formula results. It times creation and calculation of a fresh workbook model with the same clock, after one warmup and over five trials per build. The order alternates. Browser startup, reading the XLSX, comparing results and editing are outside the timer. Each trial must match every saved formula result. It must also reproduce the typed cell values and direct dependency lists across all runs and builds. After the timed runs, the benchmark changes the most frequently referenced literal, verifies dependent formulas change and checks the edit against another full calculation.

This is a focused test of six variations on one problem. Timings depend on the computer, load and browser. They provide little information about unrelated worksheets. Blood reuses bounded sorted arrays within one calculation pass. Each formula keeps its own reads. Caller-relative functions, volatile expressions, unsafe inputs, iterative calculations and audit traces skip the optimization.

### Excel formula replay with GRID

The [GRID Spreadsheet Benchmark compatibility-v1](https://github.com/GRID-is/spreadsheet-benchmark/tree/compatibility-v1) is a separate function test. We use the [saved Windows Excel results](https://github.com/GRID-is/spreadsheet-benchmark/tree/compatibility-v1/reports/grid-19.0.0), the original workbooks and the unmodified [scoring rules](https://github.com/GRID-is/spreadsheet-benchmark/blob/compatibility-v1/METHOD.md). The name of that report identifies where to find the Excel observations. No other engine runs as a competitor.

[grid-engine.mjs](grid-engine.mjs) opens each fixture in a fresh offline Chromium process with the installed app. Only file bytes, the workbook name and the requested addresses go to the importer. The adapter discards saved results and iteration seeds before evaluating. A deliberately incorrect cached answer has to recalculate to 3 before replay begins. GRID reads the requested cells including spill children, classifies skips, checks types, numbers, text and spill extents, and charges load failures and timeouts to the score. The 60-second limit applies to each workbook. No timing is reported.

[grid-score.mjs](grid-score.mjs) checks the pinned input files and manifest, case identity and order, saved reference values, spill records, 1,783 files across eight named test suites, the official score totals and the hashes of the browser app and adapter. The [public result](../results/grid.json) contains aggregate counts and build information. `npm run check:grid` verifies those aggregates against this installation without rerunning any workbook. The two large Roman numeral and rounding workbooks carry about half the pooled weight. For balance the report also gives the arithmetic mean of the eight suite percentages. The public cases informed development. Treat this as a regression test.

[Function counts](grid-functions.mjs) give each case to the first name in GRID’s function list. Cases without a name and names outside the public function catalogue get separate rows. Every scored result, exclusion and difference must reconcile to the upstream totals. The report includes the number of cases with several names, since agreement can depend on another call. It joins this index with the worksheet's Blood and helper names. A dash means the rate has no denominator. Helper and alias availability alone cannot establish Excel compatibility.

Use Node 24.17.0, Git, npm, bzip2, the installed worksheet packages and Playwright Chromium. Start in `benchmarks` after rebuilding the offline app. Keep the app unchanged until replay and verification finish. The sparse checkout and minimal dependencies omit unrelated engine implementations.

```sh
base="$PWD"
mkdir -p .out
git clone --branch compatibility-v1 --depth 1 --no-checkout \
  https://github.com/GRID-is/spreadsheet-benchmark.git .out/grid
cd .out/grid
test "$(git rev-parse HEAD)" = 7b6278e39e38453a0420d5c0b3786ca860f3064d
git sparse-checkout set --cone suites src replay data reports/grid-19.0.0
git checkout
npm install --prefix ../grid-deps --ignore-scripts --no-audit --no-fund \
  @borgar/zip@1.0.0 @borgar/xlsx-convert@5.8.1
ln -s ../grid-deps/node_modules node_modules
export TZ=UTC LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8 GRID_ROOT="$PWD"
node "$base/real/grid-engine.mjs" --source reports/grid-19.0.0 --out ../grid-report
node src/score.ts ../grid-report --json
node "$base/real/grid-score.mjs" --write ../grid-report
cd "$base"
npm run check:grid
```

To check just the adapter, run `node "$base/real/grid-engine.mjs" --verify-recalc` in the GRID checkout. A small replay can use `--suite fast-formula-parser` and a different output directory. Verify that run with `--smoke` instead of `--write`. A partial report cannot replace the published totals.

GRID's [reports](https://github.com/GRID-is/spreadsheet-benchmark/blob/compatibility-v1/reports/LICENSE) are licensed under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). These are new Khartoum calculations compared with their recorded Excel values. The upstream code uses Apache-2.0. Each test set keeps its [own license](https://github.com/GRID-is/spreadsheet-benchmark/blob/compatibility-v1/THIRD-PARTY-NOTICES). No third-party fixtures are shipped. Results can change with the system year for dates that omit it.

### Compare two Blood builds

To check a local rebuild, first save the release copy of `Khartoum.html` outside your checkout. Follow the [GRID setup](#excel-formula-replay-with-grid) through the `export` command and return to `benchmarks`. Use trusted HTML builds. The comparison runs their code in separate offline Chromium instances.

```sh
node real/rebuild-grid.mjs /path/to/release/Khartoum.html ../khartoum/Khartoum.html
```

The [comparison](rebuild-grid.mjs) uses the official list of cases, including skipped cases. It fixes both clocks to 06:00 UTC on 28 December 2026. It compares the value, type and spill range at each case address and at the additional cells in Excel’s recorded spills. It checks the file and case totals for each suite. It reuses each browser for up to 300 files and prints the two app hashes and counts of differences.

A match tells you how the two builds behaved on these inputs. It cannot certify a new Excel score. This check leaves the compatibility report unchanged.

### Published revision

The original comparison used revision `7aea6c6b9a28065c30db5201238ccd687d69b0e8`. To reproduce the historical protocol, use that revision in a separate copy. The replay commands below regenerate the benchmark files in that copy. The current [recorded build checks](recorded.cjs) protect the published data from silently acquiring a new engine or app digest.

## Reproduce the replay

Use Node 22 with the locked packages in `benchmarks` and `khartoum/web`, Playwright Chromium, a Python environment with openpyxl 3.1.5, and LibreOffice Calc with matching Python UNO bindings. Set `PYTHON` to the interpreter with UNO if it differs from `python3`. Set `SOFFICE` to the executable if needed. Start here in `benchmarks/real` with a quiet local host.

```sh
npm --prefix .. ci
npm --prefix ../../khartoum/web ci
(cd ../../khartoum/web && npx --no-install playwright-core install chromium)
python3 -m venv ../.out/parse-env
../.out/parse-env/bin/python -m pip install openpyxl==3.1.5
../.out/parse-env/bin/python prepare.py
node node.cjs khartoum
"${PYTHON:-python3}" office.py
node node.cjs hyperformula
node qualify.cjs
sh round.sh 1
node open.cjs
sh round.sh 2
sh round.sh 3
node combine.cjs
node aggregate.cjs
node retention.cjs
node check-retention.cjs --publish
npm --prefix .. run docs
npm --prefix .. test
npm --prefix .. run workbook
"${PYTHON:-python3}" audit-workbook.py
```

The first step in Python downloads the pinned 15 MB archive to the ignored working directory. To supply an existing archive pass its path after `prepare.py`. The digest must match. The scripts keep normalized cell values and screening vectors in `benchmarks/.out`. These may contain sensitive information from forum examples. Keep them local. The repository publishes only anonymous case metadata, per-file timings, counts, checksums and the reproduction code. The combination and aggregation commands regenerate the checked-in reports. Small variations in timing are expected.

The exported workbook has a **Verified** summary, **BySize** for comparisons by formula count, **FileMedians** with one row per paired file, **FileRuns** with each original trial and **Corpus** with all 400 decisions. Controls and Browser are independent synthetic workloads. The final command opens the exported benchmark report in a private Calc session, forces recalculation and compares every formula with its stored result. It then tests both positions of the synthetic row-count selector. Rebuilding leaves the original dataset untouched.

## Untimed retention checks

[retention.cjs](retention.cjs) opens each original, exports to an XLSX buffer in memory and reimports that buffer in the same offline page. It compares tab names and order, formula positions and the formula text Khartoum holds in its model. For structurally eligible cases it compares internal result type and text after the round trip with the original import. This measures consistency of an import and export cycle. It does not assess arbitrary formatting, macros, drawings, Excel compatibility or equivalence of every OOXML part.

As a separate negative control the script replaces the cached formula answers in each eligible source file with a distinct string marker, then imports that copy without changing the formulas. It checks that all original calculated results survive the substitution. Only the number of changed caches and the number of equal results appear in the [public retention data](../results/retention.json). Unchanged answers can still be incorrect. This test only checks that those results do not depend on the saved answers.

## Attribution

Zeyao Ma, Bohan Zhang, Jing Zhang, Jifan Yu, Xiaokang Zhang, Xiaohan Zhang, Sijia Luo, Xi Wang and Jie Tang. [SpreadsheetBench](https://arxiv.org/abs/2406.14991), NeurIPS 2024. [Verified 400](https://github.com/RUCKBReasoning/SpreadsheetBench) was released with Shortcut.ai in December 2025. The source and adaptations of its case metadata are shared under [CC BY-SA 4.0](https://creativecommons.org/licenses/by-sa/4.0/). Changes include selecting one completed workbook per task, structural screening, computing formula counts, proposing single-cell changes and adding measurements. The timing protocol and conclusions are ours.
