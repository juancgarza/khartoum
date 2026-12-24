# Building and verifying Khartoum

The release includes prebuilt Linux executables and the standalone HTML app. To build from source, use the following commands in the directory that contains `launch.sh`. The tested toolchain is Linux x86-64, [Blood](https://github.com/anomalyco/blood/releases/tag/v0.0.19) 0.0.19, Clang 19, LLVM's `wasm-ld` 19, Python 3.12, Node.js 22 and npm. The wrapper uses `BLOOD_BIN`, a local `.toolchain/blood`, or a compiler found on PATH. Supply an absolute path for overrides. The WebAssembly scripts accept `BLOOD_WASM_LD`.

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
npm run test:reference
npm run test:numeric
node suite.cjs formulas groups demo compare accessibility
npm run bench
npm run samples
cd ../design
python3 build.py
node test.cjs
```

The named-suite command runs a smaller subset. The accessibility suite checks grid navigation, the names and roles Chromium exposes and 17 app and sandbox states with axe-core. It complements manual testing with assistive technology. `npm run samples` regenerates the checked-in examples and formula lab in a clean browser profile, so keep personal edits under other filenames. `OPENPYXL=1` enables the independent Python spreadsheet checks. `KH_CALC=/path/to/soffice` enables the LibreOffice chart import check. Install Poppler for PDF text checks. `SHOTS=1` writes diagnostic browser images in `/tmp`. The [design guide](khartoum/design/README.md) describes the editable captures and the offline board sandbox.

### Formula checks and timing

`npm run test:reference` loads the IronCalc test dependency in Node for value and type comparisons only. It also checks that the worksheet omits the reference Wasm. The browser gets the list of available formulas directly from Blood. The release runtime has no alternate evaluator. Run `python3 scripts/check-statistics.py` from the checkout with SciPy 1.14.1 and NumPy 1.26.4 for additional numerical checks.

For comparative timing use the [separate harness](benchmarks/README.md). Browser timings and the three-engine comparisons use different workloads. The harness validates results on every trial. The optional comparison packages, original video and rendering tools stay outside application releases.

### Distribute

From the project root, after building and testing, run the following with Python 3.12 on Linux.

```sh
(cd khartoum/web && npm run build:offline && npm run build && npm run build:cloudflare)
python3 scripts/package-release.py
(cd release && sha256sum -c SHA256SUMS)
python3 scripts/verify-install.py release/Khartoum-linux-x86_64.tar.gz
node khartoum/web/verify-archive.cjs
```

The static ZIP contains just the built React site. The Cloudflare Pages ZIP adds `_headers` and `404.html` at its root and can be uploaded directly. The React source ZIP includes the frontend, Workers configuration, notices and compiled Wasm inputs. The Linux archive contains the source, tests, local launcher, native executables, browser workbook, sample documents and design sandbox. The offline ZIP contains the self-contained workbook, review sandbox and samples. Archives use a fixed file list, normalized timestamps and checksums. They exclude the private board link, mutable stores, browser profiles, package caches and locally installed compilers. Rebuilding examples can change the bytes of office or PDF files.

The install test unpacks to a path containing spaces. It checks the file manifest, command-line macro output, a real application download, separate demo and regular profiles, preservation of SQL rows, pending work and bucket objects, and refusal of damaged backups and occupied destinations.

## Source map

| Component | Starting points |
|---|---|
| Terminal, CSV and formulas | [main.blood](khartoum/main.blood), [formula.blood](khartoum/formula.blood), [functions.blood](khartoum/functions.blood), [dependencies.blood](khartoum/dependencies.blood) |
| Browser calculations | [workbook.blood](khartoum/workbook.blood), [numeric.blood](khartoum/numeric.blood), [arrays.blood](khartoum/arrays.blood), [blood-model.js](khartoum/web/blood-model.js), [dependencies.js](khartoum/web/dependencies.js) |
| Excel read and write | [excel.js](khartoum/web/excel.js), [excel-writer.js](khartoum/web/excel-writer.js), [excel-rules.js](khartoum/web/excel-rules.js) |
| Macro interpreter | [program.blood](khartoum/program.blood), [macros.blood](khartoum/macros.blood), [macros.js](khartoum/web/macros.js) |
| Sheet and app | [worksheet.js](khartoum/web/worksheet.js), [grid.js](khartoum/web/grid.js), [workbook.js](khartoum/web/workbook.js), [studio.js](khartoum/web/studio.js) |
| UI and board | [palette.css](khartoum/web/palette.css), [shell.js](khartoum/web/shell.js), [appearance.js](khartoum/web/appearance.js), [build.py](khartoum/design/build.py) |
| HTTP, SQL and PostgreSQL | [server.blood](vault/server.blood), [database.blood](vault/database.blood), [pg_server.blood](vault/pg_server.blood) |
| Redis and S3 | [redis.blood](vault/redis.blood), [stream_groups.blood](vault/stream_groups.blood), [s3_delivery.blood](vault/s3_delivery.blood), [multipart.blood](vault/multipart.blood) |

## Formula conventions

The XML and UI adapters use English Excel spellings. Useful specification examples include Microsoft's [LINEST](https://support.microsoft.com/en-us/excel/functions/linest-function), [BETA.DIST](https://support.microsoft.com/en-us/excel/functions/beta-dist-function), [PRICE](https://support.microsoft.com/en-au/excel/functions/price-function), [ODDFPRICE](https://support.microsoft.com/en-us/excel/functions/oddfprice-function), [ODDLPRICE](https://support.microsoft.com/en-us/excel/functions/oddlprice-function), [ACCRINT](https://support.microsoft.com/en-us/excel/functions/accrint-function) and [VDB](https://support.microsoft.com/en-us/excel/functions/vdb-function) documentation. Inspect the Blood tests for representative inputs and supported cases.

## Notices

- Blood, including its bsqlite and regex packages, is covered by [Anomaly's MIT license](vault/blood-license.txt). See also [dependency notices](licenses/blood-dependencies.md) and [Unicode](licenses/blood-unicode.txt).
- The browser includes static English formula metadata from IronCalc under the [MIT license](licenses/ironcalc-mit.txt). Its test-only WebAssembly package has [separate dependencies](licenses/ironcalc-dependencies.md). The runtime uses [fflate](licenses/fflate.txt), [SSF](licenses/ssf.txt) and [frac](licenses/frac.txt) for workbook files and display formatting.
- Icons are from [Lucide](khartoum/web/lucide-license.txt). The interface uses [OpenMono](khartoum/web/fonts/OpenMono-OFL.txt) and an [Anton](khartoum/web/fonts/Anton-OFL.txt) wordmark. Fonts and visual assets are local.
