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
