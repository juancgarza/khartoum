# Building and verifying Khartoum

The release includes prebuilt Linux executables and the standalone HTML app. To build from source, use the following commands in the directory that contains `launch.sh`. The tested toolchain is Linux x86-64, [Blood](https://github.com/anomalyco/blood/releases/tag/v0.0.19) 0.0.19, Clang 19, LLVM's `wasm-ld` 19, Python 3.12, Node.js 22 and npm. The wrapper uses `BLOOD_BIN`, a local `.toolchain/blood`, or a compiler found on PATH. Supply an absolute path for overrides. The WebAssembly scripts accept `BLOOD_WASM_LD`.

## Verify the published build

Start from a clean checkout to check the [published results](benchmarks/real/README.md#check-an-existing-report). The committed [offline worksheet](khartoum/Khartoum.html) already contains both Blood modules. When the local Wasm files are absent, the packer uses these exact bytes to build the React site and the agent. Install the locked dependencies from the repository root.

```sh
npm --prefix khartoum/web ci
npm --prefix khartoum/agent ci
npm --prefix benchmarks ci
npm --prefix benchmarks test
npm --prefix khartoum/web run build:cloudflare
```

A fresh Blood compilation can produce different bytes. To check a rebuild, keep a copy of the original `Khartoum.html` outside the checkout before running the build below. Then run `node scripts/verify-rebuild.cjs /path/to/original/Khartoum.html`. Use trusted builds only. The [comparison](scripts/verify-rebuild.cjs) loads their Wasm modules with the current worksheet driver. It reports the file and module hashes, compares function names and checks calculations, spills, edits and SQLite files going in both directions.

For a broader check, [compare the two builds on all 1,783 GRID workbooks](benchmarks/real/README.md#compare-two-blood-builds). This runs both apps offline with the same clock and checks cell values and spill ranges. A successful comparison covers the tested inputs. The published reports still require the original hashes. Keep the original checkout for those checks or repeat the compatibility runs for the new build.

## Build

Use the same LLVM toolchain for Clang and LLD when building WebAssembly. Clang 18 rejected the IR that Blood emitted in the clean build test. The scripts look for Clang alongside the selected linker. If the tools are installed separately, put the Clang 19 directory first on PATH before building.

```sh
./blood --version
export BLOOD_CPU=generic
(cd vault && ../blood pkg fetch && ../blood check && ../blood test && ../blood build --release -o vault)
(cd khartoum && ../blood pkg fetch && ../blood check && ../blood test && ../blood build --release -o khartoum)
(cd khartoum/web && npm ci)
./khartoum/build-web.sh
python3 khartoum/design/build.py
```

Run `../blood lint` in each Blood package. The pinned bsqlite and regex source has upstream lint advice. Its fetched files and the compiler's local database stay in `.blood/`. The native build uses the dependency pinned in [vault/package.lock](vault/package.lock). The browser uses an isolated single-owner database worker. [prepare.py](vault/wasm/prepare.py) assembles a private build copy of the same package, removing the native contention wait on that target only.

[build-web.sh](khartoum/build-web.sh) builds the two Blood WebAssembly modules and bundles number formatting, ZIP support, the worksheet and embedded assets. For UI changes after the first build, run `python3 khartoum/web/pack.py`. For changes to web dependencies in the standalone workbook, run `npm run build:offline` in `khartoum/web`. Generated modules, local dependency folders and compiler caches are disposable. The browser artifact is `khartoum/Khartoum.html`.

## React site

See the [React deployment guide](khartoum/web/README.md). Use Node 22.12 or newer within Node 22. In `khartoum/web`, run `npm ci`, `npm run build` and `npm run test:site`. The Vite site uses the same program as the offline workbook. The packer can read both Wasm modules from the existing standalone file in a checkout without generated binaries. Regenerate both modules before packaging the editable source ZIP. Run `./launch.sh --react --demo` from the repository root to use the React build with Vault.

For [Cloudflare](khartoum/web/README.md#cloudflare), use Node 22.19 or later within Node 22. `npm run build:cloudflare` writes the static assets and derives a content security policy from the bundled scripts. With Chromium installed, `npm run test:cloudflare` builds and exercises the site in both the Workers and Pages simulators using a pinned Wrangler CLI. This runs locally without an account. It verifies headers, 404s for local-only routes, recalculation, macros, SQL, persistence, narrow screens and offline exports.

## Test

### Native

The Blood tests cover the native worksheet, macros and Vault components. The protocol suites launch disposable stores with independent loopback ports. Install developer dependencies in an isolated environment. Use a curl, psql or redis-cli executable from your system for the corresponding client checks.

```sh
python3 -m venv .venv
. .venv/bin/activate
python3 -m pip install boto3 redis==5.2.1 psycopg2-binary 'psycopg[binary]' openpyxl
./vault/test.sh
python3 scripts/test-terminal.py
python3 scripts/verify-install.py
```

Optional checks run the same stream commands against a temporary Redis 7 server and exercise a Node client or AWS CLI. The Redis reference process uses a private Unix socket. The AWS tests specify the disposable endpoint directly.

```sh
REDIS_REFERENCE="$(command -v redis-server)" python3 vault/tests/groups.py
npm install --prefix .client-tests pg@8.16.3
NODE_PATH="$PWD/.client-tests/node_modules" python3 vault/tests/node_pg.py
python3 -m pip install awscli
python3 vault/tests/aws_cli.py
```

The release checks used Redis 7.0.15, redis-py 5.2.1, psql 16.16, Psycopg 2.9.9 and 3.3.11, node-postgres 8.16.3, boto3 1.34.46 and 1.45.7, and AWS CLI 1.46.3. Use matching boto3 and botocore versions for each AWS environment. All checks use fixtures or local clients.

### Browser and design board

Install Chromium via Playwright, or set `CHROME=/absolute/path/to/chromium`. Run in `khartoum/web` after `npm ci` and an app build.

```sh
npx --no-install playwright-core install chromium
npm test
npm run test:numeric
node suite.cjs transform transform-linked power-query query-joins query-calendar power-query-export
node suite.cjs guide formulas function-arguments paste clipboard-html tables table-macro pivot pivot-report pivot-matrix solver sheet-group custom-views split-panes cell-styles workbook-statistics page-breaks playbill compatibility recheck weekend matinee refresh
npm run bench
npm run samples
cd ../design
python3 build.py
node test.cjs
```

The Wasm link step in [wasm-link.sh](khartoum/web/wasm-link.sh) reserves an 8 MiB stack below the data section. This lets the evaluator return `#DEPTH!` for deeply nested expressions. `npm run test:numeric` compares 19,880 typed results with the general Blood evaluator. It also exercises 64 and 150 levels of nesting and checks the calculation after a depth error. The terminal test repeats those cases against the release executable.

The named-suite command runs a smaller subset. The clipboard test writes its own sample inside a fresh Chromium profile before reading the clipboard. It checks Excel-style and Sheets metadata, typed values, formula review, merges, protection of existing input rules and XLSX recovery. The parser reads [HTML clipboard tables](https://learn.microsoft.com/en-us/windows/win32/dataxchg/html-clipboard-format) in a detached template. Its Sheets value and R1C1 fields follow the [LibreOffice HTML reader](https://github.com/LibreOffice/core/blob/master/sc/source/filter/html/htmlpars.cxx). The Edit menu uses [Clipboard.write](https://developer.mozilla.org/en-US/docs/Web/API/Clipboard/write) where available. `node matinee.cjs --write` builds the portable workbook and PDF in `release/` and both files in `khartoum/examples/`. The test edits the minimum, moves an order between days and checks the linked result after exporting and reopening an Excel Power Query workbook. `node suite.cjs guide` reads the published formulas, regression inputs and forecast formulas out of Markdown, enters them in the worksheet and checks the reported numbers. `REACT_SITE=1` runs browser suites against a built React site. The accessibility suite checks grid navigation, the names and roles Chromium exposes and 27 app and sandbox states with axe-core. It complements manual testing with assistive technology. `npm run samples` regenerates the checked-in examples and formula lab in a clean browser profile, so keep personal edits under other filenames. `OPENPYXL=1` enables the independent Python spreadsheet checks. `KH_CALC=/path/to/soffice` enables the LibreOffice chart import check. Install Poppler for PDF text checks. `SHOTS=1` writes diagnostic browser images in `/tmp`. The [design guide](khartoum/design/README.md) describes the editable captures and the offline board sandbox.

For an optional offline check in three rendering engines, run the following in `khartoum/web`. The script accepts one or more of `chromium`, `firefox` and `webkit`. It also accepts `CHROME`, `FIREFOX` and `WEBKIT` executable overrides. Playwright's browser builds are the tested targets. The check blocks HTTP and HTTPS during workbook operations and reports any attempted request.

```sh
npx --no-install playwright-core install chromium firefox webkit
node cross-browser.cjs
```

Run `node suite.cjs status-bar legacy-arrays branch-arrays lookup-modes` to cover visible selection summaries, clipboard fallback, conditional range calculations and lookups. The lookup suite compares binary searches in both directions against a separate linear walk. Set `AUDIT_OUT` to an existing directory to keep exported test workbooks for inspection.

### Workbook agents

Use the same worksheet build as the browser tests. The agent bundles its own copy of the Blood WebAssembly module. Rebuild it after changing the engine, worksheet reader or tools. From the repository root, run the following.

```sh
cd khartoum/agent
npm ci --ignore-scripts
npm test
npm run check:review
npm run check:workbooks
```

The tests cover both generations of the MCP TypeScript client, scoped tools, typed cell checks and CLI exit codes, grouped data questions, untrusted cell text, the loopback model protocol, proposals, replay, and imports used by the compiled reader. They need no model weights. The last two commands use Chromium and the dependencies in `khartoum/web`. Pass more `.xlsx` and `.khartoum` files to `node check-workbooks.cjs` to compare every cell's type, value and array metadata in the two runtimes at the same clock. With the 400 verified files prepared under `benchmarks/.out/verified`, a full run used the following command in Bash from `khartoum/agent`.

```sh
find ../../benchmarks/.out/verified -name '*.xlsx' -print0 | sort -z |
  xargs -0 node check-workbooks.cjs ../examples/*.{xlsx,khartoum}
```

Run `node table-checks-check.cjs` and `node table-suggestions-check.cjs` from `khartoum/web` for independent tests of row rules and suggested calculations. `node suite.cjs agent-tables agent-files` checks rule selection, file batches, cancellation and report privacy. The web worker and CLI share the module list in `reader-build.cjs`, the isolated reader in `reader-entry.js` and the replay logic in `agent-batch.js`. Rebuild both after editing those files.

The comparison also checks worksheet link totals and the first 32 example connections from the browser and CLI at the same clock. In `khartoum/web`, run `node sheet-links-check.cjs` for an independent shortest-path and component check against the Blood WebAssembly engine. The browser suite `node suite.cjs sheet-links` exercises the diagram, report, recipes, range selection and undo.

This checks consistency within Khartoum. Independent Excel comparisons are tracked separately. See [the agent guide](khartoum/docs/agent.md) for the local model commands, data boundary and sample files.

### Formula checks and timing

`npm run test:reference` loads the IronCalc test dependency in Node for value and type comparisons only. It also checks that the worksheet omits the reference Wasm. The browser gets the list of available formulas directly from Blood. The release runtime has no alternate evaluator. Run `python3 scripts/check-statistics.py` from the checkout with SciPy 1.14.1 and NumPy 1.26.4 for additional numerical checks.

Optional independent numerical checks use the same SciPy and NumPy versions. Run these from the repository root after building. The first check covers 680 statistical outputs. The browser checks compare 389 report values, 160 linear and integer models and 96 continuous models with independent results. Limit BLAS threads to keep solver timings stable.

```sh
python3 -m pip install scipy==1.14.1 numpy==1.26.4
python3 scripts/check-statistics.py
node scripts/check-lookups.cjs
(
  cd khartoum/web
  export SCIPY=1 OPENBLAS_NUM_THREADS=1
  node solver-check.cjs
  node solver-smooth-check.cjs
  node suite.cjs analysis-tools
)
```

### Excel file checks

Read the [compatibility guide](khartoum/docs/compatibility.md) and the [reproduction instructions](benchmarks/real/README.md#current-compatibility-run) before updating any results. `cd benchmarks && npm test` checks the current workbook hash and the recorded evidence. `npm run parity` in that directory recalculates the 400-file run and feature examples from local fixtures. [GRID](benchmarks/real/README.md#excel-formula-replay-with-grid), the [complete archive](benchmarks/real/README.md#all-5455-distinct-spreadsheetbench-workbooks), [file pairs](benchmarks/real/README.md#paired-workbook-explanations-and-change-maps) and [recovery trials](benchmarks/real/README.md#recover-one-altered-input) use separate runners. Keep the installed worksheet and engine unchanged through every run. The measurements in the published comparison have their own source revision and checksums. Raw workbooks, inputs and extracted results stay under `benchmarks/.out`.

After changing the build and regenerating the evidence, run `npm run docs`, `npm run compatibility` and `npm run scorecard` in `benchmarks`. These update the compatibility guide, the [offline report](benchmarks/compatibility.html), both `Compatibility` examples and the portable workbook in `release/`. `npm run check:compatibility` tests the report in offline Chromium. Run `node real/compatibility/check.cjs chromium firefox webkit` with all three Playwright browsers installed for a cross-browser pass. Check the included examples with `npm run check:scorecard` or [force an independent Calc recalculation](benchmarks/real/README.md#open-the-results-in-excel).

For comparative timing use the [separate harness](benchmarks/README.md). Browser timings and the three-engine comparisons use different workloads. The harness validates results on every trial. The optional comparison packages, original video and rendering tools stay outside application releases.

For your own files, use the [batch workbook check](khartoum/docs/compatibility.md#check-several-workbooks-together). Run `node khartoum/web/audit-files-test.cjs` to exercise the command on generated inputs, including missing answers, hidden cells, macro formats, missing files and a damaged workbook.

### Distribute

From the project root, after building and testing, run the following with Python 3.12 on Linux.

```sh
(cd khartoum/web && npm run build:offline && npm run build && npm run build:cloudflare)
(cd khartoum/agent && npm test)
(cd benchmarks && npm test && npm run check:compatibility)
python3 scripts/package-release.py
(cd release && sha256sum -c SHA256SUMS)
python3 scripts/verify-install.py release/Khartoum-linux-x86_64.tar.gz
node khartoum/web/verify-archive.cjs
python3 scripts/verify-agent.py
python3 scripts/verify-agent.py --starter
python3 scripts/verify-web.py
```

The last check installs the dependencies from the React source ZIP in a temporary folder. It rebuilds and compares the offline HTML, Vite site and all Cloudflare assets byte for byte, then runs the site tests. To use an existing npm cache without downloading packages, add `--offline`.

The static ZIP contains just the built React site. The Cloudflare Pages ZIP marks the workbook offline and adds `_headers` and `404.html` at its root. The verifier compares the script hashes in that policy with the three inline scripts. Upload the Pages ZIP directly. The React source ZIP includes the frontend, Workers configuration, notices and compiled Wasm inputs. The Linux archive contains the source, tests, local launcher, native executables, browser workbook, sample documents and design sandbox. The Linux archive and offline ZIP include the changelog. The offline ZIP also includes the self-contained worksheet, `Compatibility.html` report, review sandbox and samples. Archives use a fixed file list, normalized timestamps and checksums. They exclude the private board link, mutable stores, browser profiles, package caches and locally installed compilers. Rebuilding examples can change the bytes of office or PDF files.

The install test unpacks to a path containing spaces. It checks the file manifest, command-line macro output, a real application download, separate demo and regular profiles, preservation of SQL rows, pending work and bucket objects, and refusal of damaged backups and occupied destinations.

## Source map

| Component | Starting points |
|---|---|
| Terminal, CSV and formulas | [main.blood](khartoum/main.blood), [formula.blood](khartoum/formula.blood), [functions.blood](khartoum/functions.blood), [dependencies.blood](khartoum/dependencies.blood) |
| Formula entry and live previews | [function-arguments.js](khartoum/web/function-arguments.js), [function-inputs.js](khartoum/web/function-inputs.js), [function-preview.js](khartoum/web/function-preview.js), [argument-range.js](khartoum/web/argument-range.js) |
| Browser calculations | [workbook.blood](khartoum/workbook.blood), [numeric.blood](khartoum/numeric.blood), [arrays.blood](khartoum/arrays.blood), [blood-model.js](khartoum/web/blood-model.js), [dependencies.js](khartoum/web/dependencies.js) |
| Excel read and write | [excel.js](khartoum/web/excel.js), [excel-writer.js](khartoum/web/excel-writer.js), [excel-rules.js](khartoum/web/excel-rules.js) |
| Tables, PivotTables and summaries | [tables.js](khartoum/web/tables.js), [pivot-layout.js](khartoum/web/pivot-layout.js), [pivot-report.js](khartoum/web/pivot-report.js), [pivot-field-list.js](khartoum/web/pivot-field-list.js), [pivots.js](khartoum/web/pivots.js), [pivot-writer.js](khartoum/web/pivot-writer.js) |
| Forecasting and analysis | [forecast.blood](khartoum/forecast.blood), [forecast_fit.blood](khartoum/forecast_fit.blood), [analysis-tools.js](khartoum/web/analysis-tools.js), [what-if.js](khartoum/web/what-if.js) |
| Optimization | [solver.blood](khartoum/solver.blood), [simplex.blood](khartoum/simplex.blood), [integer_search.blood](khartoum/integer_search.blood), [solver_smooth.blood](khartoum/solver_smooth.blood), [solver-model.js](khartoum/web/solver-model.js) |
| Get & Transform | [refresh.js](khartoum/web/refresh.js), [transform.blood](khartoum/transform.blood), [transform_join.blood](khartoum/transform_join.blood), [transform_calendar.blood](khartoum/transform_calendar.blood), [query-compile.js](khartoum/web/query-compile.js), [query-writer.js](khartoum/web/query-writer.js), [power-query-package.js](khartoum/web/power-query-package.js) |
| Model and connected data | [cube_model.blood](khartoum/cube_model.blood), [cube_expressions.blood](khartoum/cube_expressions.blood), [connected.blood](khartoum/connected.blood), [transform-editor.js](khartoum/web/transform-editor.js) |
| Cell formatting and cleanup | [cell-styles.js](khartoum/web/cell-styles.js), [excel-styles.js](khartoum/web/excel-styles.js), [workbook-statistics.js](khartoum/web/workbook-statistics.js), [workbook-performance.js](khartoum/web/workbook-performance.js) |
| Layout, views and interchange | [split-panes.js](khartoum/web/split-panes.js), [custom-views.js](khartoum/web/custom-views.js), [page-breaks.js](khartoum/web/page-breaks.js), [print-layout.js](khartoum/web/print-layout.js), [compatibility.js](khartoum/web/compatibility.js) |
| Macro interpreter | [program.blood](khartoum/program.blood), [macros.blood](khartoum/macros.blood), [macros.js](khartoum/web/macros.js) |
| Sheet and app | [worksheet.js](khartoum/web/worksheet.js), [grid.js](khartoum/web/grid.js), [workbook.js](khartoum/web/workbook.js), [studio.js](khartoum/web/studio.js) |
| UI and board | [palette.css](khartoum/web/palette.css), [shell.js](khartoum/web/shell.js), [appearance.js](khartoum/web/appearance.js), [build.py](khartoum/design/build.py) |
| HTTP, SQL and PostgreSQL | [server.blood](vault/server.blood), [database.blood](vault/database.blood), [pg_server.blood](vault/pg_server.blood) |
| Redis and S3 | [redis.blood](vault/redis.blood), [stream_groups.blood](vault/stream_groups.blood), [s3_delivery.blood](vault/s3_delivery.blood), [multipart.blood](vault/multipart.blood) |

## Formula conventions

The engine, macros, query steps and XML adapters use English Excel spellings. The worksheet translates formulas at the editing boundary. See the [formula language guide](khartoum/docs/formula-language.md) for the function identifier sources and regional syntax. Run `node suite.cjs formula-language guide` from `khartoum/web` after changing the catalogue or token handling. Useful specification examples include Microsoft's [LINEST](https://support.microsoft.com/en-us/excel/functions/linest-function), [BETA.DIST](https://support.microsoft.com/en-us/excel/functions/beta-dist-function), [PRICE](https://support.microsoft.com/en-au/excel/functions/price-function), [ODDFPRICE](https://support.microsoft.com/en-us/excel/functions/oddfprice-function), [ODDLPRICE](https://support.microsoft.com/en-us/excel/functions/oddlprice-function), [ACCRINT](https://support.microsoft.com/en-us/excel/functions/accrint-function) and [VDB](https://support.microsoft.com/en-us/excel/functions/vdb-function) documentation. Inspect the Blood tests for representative inputs and supported cases.

## Notices

- The agent build collects the bundled runtime licenses from the esbuild manifest into `Third-party notices.txt`. The agent ZIP includes this file, the Blood and workbook notices, four sample inputs, two recipes, two proposals and the offline worksheet. No model weights are distributed.

- Blood, including its bsqlite and regex packages, is covered by [Anomaly's MIT license](vault/blood-license.txt). See also [dependency notices](licenses/blood-dependencies.md) and [Unicode](licenses/blood-unicode.txt).
- The browser includes static English formula metadata from IronCalc under the [MIT license](licenses/ironcalc-mit.txt). Its test-only WebAssembly package has [separate dependencies](licenses/ironcalc-dependencies.md). The runtime uses [fflate](licenses/fflate.txt), [SSF](licenses/ssf.txt) and [frac](licenses/frac.txt) for workbook files and display formatting.
- The legacy and OpenDocument conversion worker includes a [SheetJS CE](licenses/sheetjs-apache.txt) 0.20.3 reader. [bundle.cjs](khartoum/web/bundle.cjs) applies a small build-time change to read the fixed headers of `PtgMemErr` and `PtgMemNoMem` while preserving the rest of each expression. The pinned package is fetched from `cdn.sheetjs.com`. The runtime includes the license and modification notice.
- Icons are from [Lucide](khartoum/web/lucide-license.txt). The interface uses [OpenMono](khartoum/web/fonts/OpenMono-OFL.txt) and an [Anton](khartoum/web/fonts/Anton-OFL.txt) wordmark. Fonts and visual assets are local.
