# Khartoum performance lab

[Watch and explore on Cloudflare](https://khartoum.jcgarzar.workers.dev/benchmarks/)

[Interactive charts](report.html) · [Workbook](Khartoum-Benchmarks.khartoum) · [Excel export](Khartoum-Benchmarks.xlsx) · [48-second film](../launch/output/Benchmarks/Khartoum-Benchmarks.mp4) · [Portrait](../launch/output/Benchmarks/Khartoum-Benchmarks-Vertical.mp4)

## Current compatibility

[Open the compatibility report](https://khartoum.jcgarzar.workers.dev/compatibility/) · [Download the standalone page](compatibility.html) · [Search a function](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/XLOOKUP)

The five views separate different questions. **Excel cases** checks saved Windows Excel answers with [GRID’s scoring rules](real/README.md#excel-formula-replay-with-grid). **Workbooks** covers all 5,455 distinct files in a pinned SpreadsheetBench archive. **File pairs** asks whether changed inputs explain a changed result. **Investigate** checks the steps the agent took on original workbooks. **Recovery** tests a proposed repair after changing a known input on a copy.

For the current Khartoum build, see [what works and what can change](../khartoum/docs/compatibility.md). The [untimed results](results/parity.json) identify the exact offline HTML and embedded Blood engine. They cover the complete 400-file import, save and reopen test, a cache-replacement control, recalculation of the 292 files that contain formulas, and separate public examples for specific Excel features. [Reproduce the checks](real/README.md#current-compatibility-run).

[Try the live sheet](https://khartoum.jcgarzar.workers.dev/scorecard/), download the [Excel workbook](../khartoum/examples/Compatibility.xlsx) or [open its Khartoum copy](../khartoum/examples/Compatibility.khartoum). Choose a group in `Overview!B2`, then use the **Files** table to inspect individual tasks. Enter a name in `Lookup!B2` to see scored and skipped cases. Set `Recovery!B2` to **Matching originals** to focus on cases that passed the initial checks. The [guide](../khartoum/docs/compatibility.md#explore-the-results-in-a-spreadsheet) explains each count.

## Published timing study

The following tables, interactive report and films describe the earlier build at `7aea6c6b9a28065c30db5201238ccd687d69b0e8`. The [recorded build](real/recorded.cjs) pins the checksums of the original results. The timing workloads, selected comparisons and saved outputs stay fixed so the figures can be checked against the films.

## 400 workbooks from real Excel questions

Zeyao Ma and colleagues collected [912 tasks from spreadsheet forums](https://arxiv.org/abs/2406.14991). We opened one completed XLSX from each of the 400 tasks in [SpreadsheetBench Verified](https://github.com/RUCKBReasoning/SpreadsheetBench). We used the completed files to measure import, agreement and calculation. The original benchmark scores how well a system completes instructions. The numbers below are our own measurements.

**All 400 files opened** with the original sheet and formula counts in the offline app. There were 41,269 formula cells. The median time from bytes in memory through calculation and synchronous layout was **104.6 ms**. The 95th percentile was **811.7 ms**. We observed import warnings in 54 files and formula errors in 52. Some error values can already be present in source workbooks. Opening a document does not prove that it looks or calculates the same.

In a [separate save and reopen test](results/retention.json), all 400 files kept their sheet names and order. All 41,269 formulas kept the same position and the same formula text in Khartoum’s model. This checks the model after one XLSX export and reimport. Formatting, drawings and macro behavior are outside this test.

The [structural screen](real/README.md#structural-screen) identified 126 comparable files, including 11,729 formulas with saved results. We measured load speed only where **every** formula matched in all three engines. There were 85 such files. In 45 of those, the same one-cell change produced matching changes in every engine. All values had to return to baseline after a reset.

**Could Khartoum be reading the saved answers?** We replaced all 11,729 cached results in copies of the 126 source files with an unrelated text marker. Khartoum returned the same calculated types and values for all 11,729 formulas as in the original imports. All those results were also stable after export and reimport. This includes the discrepancies documented below. Reproducing a result does not establish its correctness.

**Reading the table.** Matches are counts out of 126 files and 11,729 cells. Higher is better. Timing pairs are **median / p95 in milliseconds**, across per-workbook medians from 27 trials. Lower is faster. Each workbook gets one vote. The timers measure the warm programmatic interface, including LibreOffice's local UNO pipe. They exclude XLSX decoding, app startup and painting.

<!-- real -->

| Engine | Files matched | Cells matched | Load · 85 files | Edit · 45 files |
|---|---:|---:|---:|---:|
| Khartoum | 118 | 11,592 | 0.498 / 11.092 | 0.142 / 5.151 |
| LibreOffice Calc | 122 | 11,664 | 3.903 / 22.145 | 0.917 / 1.641 |
| HyperFormula | 87 | 10,111 | 1.633 / 31.972 | 0.170 / 4.662 |

<!-- /real -->

The median file has **10 formulas** in the load group and **11** in the edit group. The 85 shared files span 9,174 formulas, but 4,451 are in a single workbook. A median across workbooks emphasizes small jobs. Calc has the lowest 95th-percentile edit time, even though Khartoum has the lowest median. The saved results may be stale. We did not run a fresh copy of Excel. The edited values are checked by three-way agreement and a reset. See [every input file, exclusion and timing](results/verified.json) and the [method and reproduction steps](real/README.md).

## Where saved results differ

Khartoum differed from **137 of 11,729 saved results** across eight workbooks. In 53 of those cells both other engines matched the saved value. In 19 more, only Calc did. In the remaining 65 cells, none of the three engines matched. All three engines returned the same alternative in 18 of those 65 cells. A shared discrepancy could be a stale saved result or a shared calculation difference. Settling that requires a separate reference calculation.

“None matched” counts cells where every engine differed from the saved value. “Same alternative” counts the subset where all three engines agreed with one another. The functions appear in formulas that differed in Khartoum. A formula can depend on another cell, so the names alone cannot identify a bug.

<!-- differences -->

| Case | Formulas | Khartoum differences | None matched | Same alternative | Functions in affected formulas |
|---|---:|---:|---:|---:|---|
| 35739 | 99 | 52 | 0 | 0 | IF, MOD, TIME |
| 49196 | 138 | 46 | 44 | 0 | TEXT |
| 43436 | 20 | 15 | 0 | 0 | COUNTIFS, EOMONTH, FIND, MID |
| 46646 | 12 | 12 | 12 | 12 | DAY, EOMONTH |
| 51354 | 20 | 8 | 8 | 5 | DATE, EDATE, RIGHT, TEXT |
| 58723 | 40 | 2 | 0 | 0 | IF, MAX |
| 56225 | 112 | 1 | 1 | 1 | SUMIFS |
| 56599 | 74 | 1 | 0 | 0 | IFERROR, INDEX, MATCH |

<!-- /differences -->

Choose **XLSX imports** in the [interactive report](report.html) to inspect these files. The report shows the first import and the comparison using the normalized inputs separately.

## What a typical time hides

Khartoum had the lowest per-file median on **83 of 85 loads**. Edits split three ways, with Khartoum fastest in 22 files, HyperFormula in 20 and Calc in 3. On the same 45 edits the median paired difference between Khartoum and HyperFormula was just 0.003 ms. This gap is too small for a general speed claim.

The following exploratory groups use each file's formula count, with the same matching rules as above. Entries are median milliseconds. HyperFormula has the lowest median edit latency within each group even though Khartoum has the lowest pooled median. A median over all 45 files cannot be recovered by averaging the three group medians. The largest group by formula count has only five qualifying edits.

<!-- sizes -->

| Formulas per file | Operation | Files | Khartoum | Calc | HyperFormula |
|---|---|---:|---:|---:|---:|
| 1–9 formulas | load | 41 | 0.190 | 3.301 | 0.843 |
| 1–9 formulas | edit | 20 | 0.105 | 0.885 | 0.093 |
| 10–99 formulas | load | 37 | 0.874 | 4.543 | 3.023 |
| 10–99 formulas | edit | 20 | 0.354 | 0.950 | 0.297 |
| 100+ formulas | load | 7 | 8.073 | 25.742 | 24.497 |
| 100+ formulas | edit | 5 | 1.293 | 1.062 | 0.472 |

<!-- /sizes -->

One of the actual tasks scores a horse show. Another updates a school timetable on a seven-day cycle when a day number changes. The same product can load one of those sheets quickly and take longer on the other operation.

These examples show **median milliseconds** for one workbook each. They illustrate the range of cases in the full table. The headline above uses all qualifying files.

<!-- cases -->

| Case | Task | Functions | Formulas | Measurement | Khartoum | Calc | HyperFormula |
|---|---|---|---:|---|---:|---:|---:|
| 35742 | Horse show awards | IF and SUM | 2,155 | Load | 64.51 | 285.98 | 168.48 |
| 50916 | Seven-day school timetable | INDEX and MATCH | 438 | 121 results change | 28.71 | 3.93 | 7.87 |
| 47766 | Annual production bonuses | SUMIFS and VLOOKUP | 286 | 43 results change | 8.96 | 196.79 | 4.66 |
| 46121 | Monthly expenses | Full-column SUMIFS | 95 | Load | 15.95 | 8.89 | 31.97 |
| 48921 | Trim numeric codes | LEN and RIGHT | 4,451 | Load | 113.68 | 2190.00 | 146.20 |

<!-- /cases -->

### How stable were the results?

The tests ran sequentially on a two-logical-CPU Linux x86-64 VM with an Intel Xeon at 2.20 GHz. The application used the production Blood Wasm in Node 22.23.5 alongside HyperFormula 3.5.0 and LibreOffice Calc 24.2.7.2. Each block used new processes and one warm-up per file. Each position in the run order went to each engine once. All samples from all three blocks are included.

The table shows **median milliseconds per block**. Each file contributes its median over nine trials within that block. The labels KH, LO and HF refer to Khartoum, LibreOffice Calc and HyperFormula.

<!-- rounds -->

| Round | Engine order | KH load | LO load | HF load | KH edit | LO edit | HF edit |
|---|---|---:|---:|---:|---:|---:|---:|
| 1 | Khartoum → LibreOffice Calc → HyperFormula | 0.525 | 3.91 | 1.57 | 0.167 | 0.935 | 0.183 |
| 2 | LibreOffice Calc → HyperFormula → Khartoum | 0.442 | 4.15 | 1.96 | 0.149 | 0.927 | 0.170 |
| 3 | HyperFormula → Khartoum → LibreOffice Calc | 0.500 | 3.89 | 1.71 | 0.144 | 0.930 | 0.177 |

<!-- /rounds -->

## Synthetic controls

The two generated workloads make it possible to examine a single dependency pattern at 1,000 and 10,000 rows. They are separate from the real workbooks. Each row of the table shows **median / p95 in milliseconds** over 27 loads or 243 edits. See the [raw engine trials](results/engines.json).

<!-- controls -->

| Inputs | Rows | Engine | Load and first total | A1 edit | Shared E1 edit |
|---|---:|---|---:|---:|---:|
| Numeric | 1,000 | Khartoum | 7.01 / 35.91 | 0.14 / 0.22 | 0.12 / 0.22 |
| Numeric | 1,000 | LibreOffice Calc | 11.31 / 26.16 | 0.71 / 1.23 | 1.89 / 3.15 |
| Numeric | 1,000 | HyperFormula | 55.28 / 176.10 | 0.22 / 1.33 | 3.10 / 10.78 |
| Numeric | 10,000 | Khartoum | 64.07 / 107.31 | 0.83 / 1.11 | 0.84 / 1.15 |
| Numeric | 10,000 | LibreOffice Calc | 66.64 / 126.84 | 1.50 / 2.39 | 12.35 / 15.06 |
| Numeric | 10,000 | HyperFormula | 384.44 / 596.51 | 1.40 / 4.76 | 50.86 / 83.69 |
| Text + IF | 1,000 | Khartoum | 22.20 / 35.35 | 0.90 / 2.75 | 6.27 / 13.61 |
| Text + IF | 1,000 | LibreOffice Calc | 12.61 / 14.16 | 0.53 / 0.84 | 2.69 / 3.04 |
| Text + IF | 1,000 | HyperFormula | 40.08 / 53.56 | 0.18 / 0.45 | 5.82 / 10.35 |
| Text + IF | 10,000 | Khartoum | 255.33 / 331.21 | 8.31 / 18.55 | 75.96 / 134.84 |
| Text + IF | 10,000 | LibreOffice Calc | 87.28 / 509.03 | 0.78 / 5.02 | 21.80 / 153.02 |
| Text + IF | 10,000 | HyperFormula | 485.09 / 595.14 | 1.39 / 4.63 | 76.35 / 129.18 |

<!-- /controls -->

- Each sheet has N rows, 3N + 2 populated cells and N + 1 formulas. A contains the row number. D1 sums C1 through CN.
- On the numeric sheet B is 2, E1 begins at 1 and C1 contains `=A1*B1*$E$1`, filled down. Khartoum compiles this graph to reusable arithmetic instructions in Blood and formats values on demand.
- On the conditional sheet B alternates PRO and REG, E1 begins at 2 and C1 contains `=IF(B1="PRO",A1*$E$1,A1)`. The general Blood evaluator tracks actual reads. Half the rows use E1.
- Each timer starts with a blank sheet in an initialized engine. Bulk input, formula parsing, calculation and reading D1 count. Inputs are prepared in memory. Imports, startup, disk I/O, rendering and teardown are outside the timers.
- Khartoum uses the production workbook model including serialization. HyperFormula uses `setSheetContent` and `setCellContents`. Calc uses `setDataArray`, a formula seed and `fillAuto` with calculation suspended. The timer includes re-enabling calculation, reading the total and UNO calls. The harness compares every filled Calc formula with the source.
- For each engine and size, each round has one warm-up and nine measured new sheets. On each sheet we change A1 nine times, then E1 nine times. The inputs cycle through increments of 1 to 5 from the original. Each series resets its input. A mismatch in a load, last row, edit or reset aborts the run.
- Medians use the middle sample or the mean of the two middle samples. The 95th percentile uses nearest rank. JIT compilation, garbage collection and scheduling can affect small differences. The first run had unusually long Calc text timings. We retained those samples and added two rounds with rotated engine order for both suites.

## Synthetic browser measurements

Chromium 141.0.7390.37, 1280 × 850, offline. Each row has nine numeric inputs and one multiplication. The sheet also has one total. Each sample includes the synchronous worksheet update, forced layout and result read. It excludes the next paint and deferred persistence. The separate spill exercise loads `=SEQUENCE(N,2)` and reads its last value. The three rounds give 21 loads, 147 edits and 21 spills per size. Times are **median / p95 in milliseconds**. See [raw browser trials](results/browser.json).

<!-- browser -->

| Cells | Load | Edit A1 | Spill cells | Spill load |
|---:|---:|---:|---:|---:|
| 1,001 | 35.3 / 57.8 | 3.6 / 5.6 | 200 | 21.4 / 26.5 |
| 10,001 | 58.0 / 91.1 | 6.5 / 11.2 | 2,000 | 29.1 / 43.3 |
| 100,001 | 247.2 / 328.7 | 29.2 / 63.3 | 20,000 | 110.2 / 220.3 |

<!-- /browser -->

## Verify the data

Install the [worksheet packages](../khartoum/web/README.md) and the local benchmark package. Run `npm test` here to audit the results and regenerate the HTML report. Run `node docs.cjs` to check the tables or `npm run docs` to update them. Run `npm run workbook` with Playwright Chromium to export the same comparisons into a native workbook and XLSX with live formulas. The workbook generator validates those formulas against the JSON before saving.

Use the [full reproduction steps](real/README.md#reproduce-the-replay) to rerun the measurements. To smoke-test only the synthetic controls on a machine with Python UNO, run `ROWS=100,1000 REPEATS=1 EDITS=2 node run.cjs`. HyperFormula runs in this separate benchmark package using its GPL option. Neither comparison dependency ships in the app. The worksheet's compatibility checker runs separately from the timing protocol.
