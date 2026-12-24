# Khartoum performance lab

[Interactive charts](report.html) · [Engine samples](results/engines.json) · [Chromium samples](results/browser.json)

## What happened at 10,000 rows

A shared rate change on the numeric sheet recalculated 10,000 row formulas and their total in a median 0.84 ms with Khartoum. Calc took 12.43 ms and HyperFormula took 50.96 ms. All three returned 200,020,000 when E1 changed from 1 to 2. Initial load was close between Khartoum and Calc, with a difference under 0.4 ms.

The ranking changed when a text label chose a branch in each row. Calc handled a shared rate change in 21.45 ms. Khartoum took 76.62 ms, close to HyperFormula at 77.25 ms. On this sheet changing a single row took Khartoum 8.74 ms. The general path still copies thousands of unchanged inputs to reevaluate the final sum.

Each entry below gives **median / p95 in milliseconds**. Lower is faster.

| Inputs | Rows | Engine | Load and first total | A1 edit | Shared E1 edit |
|---|---:|---|---:|---:|---:|
| Numeric | 1,000 | Khartoum | 7.17 / 42.93 | 0.12 / 0.18 | 0.11 / 0.17 |
| Numeric | 1,000 | LibreOffice Calc | 11.94 / 12.37 | 0.81 / 1.18 | 1.94 / 2.31 |
| Numeric | 1,000 | HyperFormula | 40.06 / 150.05 | 0.27 / 3.37 | 2.94 / 7.70 |
| Numeric | 10,000 | Khartoum | 66.84 / 79.07 | 0.83 / 1.12 | 0.84 / 1.12 |
| Numeric | 10,000 | LibreOffice Calc | 66.49 / 75.44 | 1.50 / 2.27 | 12.43 / 13.36 |
| Numeric | 10,000 | HyperFormula | 379.09 / 476.29 | 1.37 / 5.07 | 50.96 / 77.76 |
| Text + IF | 1,000 | Khartoum | 27.40 / 50.03 | 0.74 / 1.83 | 6.30 / 13.43 |
| Text + IF | 1,000 | LibreOffice Calc | 12.76 / 13.11 | 0.52 / 0.76 | 2.71 / 2.99 |
| Text + IF | 1,000 | HyperFormula | 42.13 / 48.51 | 0.19 / 0.38 | 5.79 / 10.24 |
| Text + IF | 10,000 | Khartoum | 239.76 / 275.29 | 8.74 / 15.05 | 76.62 / 97.26 |
| Text + IF | 10,000 | LibreOffice Calc | 87.81 / 234.43 | 0.73 / 1.33 | 21.45 / 25.97 |
| Text + IF | 10,000 | HyperFormula | 503.92 / 671.45 | 1.41 / 4.50 | 77.25 / 97.87 |

## What the timers include

One Linux x86-64 VM, two logical processors, Intel Xeon at 2.20 GHz, Node 22.23.5, HyperFormula 3.5.0 and LibreOffice Calc 24.2.7.2. The two Node adapters run sequentially. Calc runs last in a separate headless process over a private local UNO pipe. The raw report records the exact Wasm SHA-256 and measurement time.

- Each sheet has N rows, 3N + 2 populated cells and N + 1 formulas. A contains the row number. D1 sums C1 through CN.
- On the numeric sheet B is 2, E1 begins at 1 and C1 contains `=A1*B1*$E$1`, filled down. Khartoum compiles this graph to reusable arithmetic instructions in Blood. It executes the program on edits and formats cells on demand.
- On the conditional sheet B alternates PRO and REG, E1 begins at 2 and C1 contains `=IF(B1="PRO",A1*$E$1,A1)`. The general Blood evaluator tracks actual reads. Half the rows use E1.
- Inputs are prepared in memory before timing. Each timer starts with a blank sheet in an initialized engine. Bulk input, formula parsing, calculation and the D1 read count. Process startup, imports, workbook construction, disk I/O, rendering and teardown are outside the engine timers.
- Khartoum uses the production Wasm and JavaScript workbook model, including serialization. HyperFormula uses `setSheetContent` and `setCellContents`. Calc uses `setDataArray`, a formula seed and `fillAuto` with calculation suspended during import. The timer includes re-enabling calculation, the total read and UNO round trips. The harness compares every filled Calc formula with the source. These are application API costs with different integration overheads.
- Each engine and sheet size gets one unrecorded warm-up, then nine new sheets, nine A1 edits and nine E1 edits on each. Edit inputs cycle through increments of 1 to 5 from the original. Each series resets its input. Every load, last row, edit result and reset is checked against an independently computed value. A mismatch aborts the run.
- There are nine load samples and 81 samples per edit type. Medians use the middle observation or the mean of the two middle observations. The 95th percentile uses nearest rank, so the load p95 is the largest observed load. Trials share a process and are subject to JIT, garbage collection and scheduling noise. Small differences deserve caution.

## Browser measurements

Chromium 141.0.7390.37, 1280 × 850 viewport, local offline worksheet. These independent trials use nine numeric inputs and one multiplication per row, with one total. They include the synchronous UI update, a forced layout and the result read. They exclude the next paint and deferred persistence. The separate spill exercise loads `=SEQUENCE(N,2)` and reads the last element. Each size gets one warm-up, seven measured loads, 49 measured edits and seven spill loads.

| Cells | Load | Edit A1 | Spill cells | Spill load |
|---:|---:|---:|---:|---:|
| 1,001 | 30.5 / 59.4 | 3.6 / 5.9 | 200 | 21.1 / 26.4 |
| 10,001 | 57.7 / 93.6 | 6.5 / 10.2 | 2,000 | 28.4 / 44.0 |
| 100,001 | 244.6 / 302.9 | 28.4 / 50.4 | 20,000 | 103.9 / 126.0 |

## Reproduce

Use Node 22, LibreOffice Calc and a Python interpreter with the matching `uno` module. On Debian or Ubuntu the packages are `libreoffice-calc` and `python3-uno`. Use `SOFFICE` and `PYTHON` to select alternate installations. From this directory run the following on a quiet machine. Keep terminal output and JSON separate.

```sh
npm ci
npm --prefix ../khartoum/web ci
(cd ../khartoum/web && npx --no-install playwright-core install chromium)
mkdir -p .out
node run.cjs > .out/engines.json
(cd ../khartoum/web && node bench.cjs) > .out/browser.json
```

Use `ROWS=100,1000 REPEATS=1 EDITS=2 node run.cjs` for a smoke check. To update the committed report, move the two full-run JSON files into `results/` and run `node report.cjs`. It verifies the sample summaries and binary hash before writing the offline charts. Refresh the text tables and regenerate the film from the same results when publishing new figures.

HyperFormula runs only in this local benchmark package using its GPL option. Neither benchmark dependency ships in the app. The compatibility checker in the worksheet development tools is separate from this measurement protocol.
