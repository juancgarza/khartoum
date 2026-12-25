# Khartoum

**Horse Sheets in Blood.** A spreadsheet with a local SQL workbench, object storage and a Redis console. Edit a figure once and follow it through a formula, a query, an object version and an event.

| Start here | What opens |
|---|---|
| [Live worksheet](https://khartoum.jcgarzar.workers.dev/) | Open the React app on Cloudflare. Your data stays in this browser. |
| [Watch the film and explore 400 workbooks](https://khartoum.jcgarzar.workers.dev/benchmarks/) | Compare Khartoum, LibreOffice Calc and HyperFormula. Download the data or follow a case from the film. |
| [Khartoum.html](khartoum/Khartoum.html) | The offline workbook. Save the file and open it in a modern browser. Includes formulas, macros and embedded SQLite. |
| [React and Vite](khartoum/web/README.md) | Install with `npm ci` in `khartoum/web`. Run `npm run dev` or deploy `dist/` after `npm run build`. |
| [Cloudflare](khartoum/web/README.md#cloudflare) | From the full Git checkout, run `sh launch/benchmark/release.sh both publish` to deploy the worksheet, films and results. The Pages ZIP and `npm run deploy:cloudflare` publish the worksheet alone. |
| `./launch.sh --react --demo` | The React interface connected to local Vault. The Linux archive includes the build. |
| `./launch.sh --demo` | The connected app with a sample database, three buckets, a versioned budget, saved queries and Redis events. |
| `./launch.sh` | A separate persistent store for your own work. |
| [Design sandbox](khartoum/design/review/play.html) | A smaller, self-contained version of the interactive design frame. Uses disposable sample data. |
| [Formula lab](khartoum/Formula-lab.xlsx) | Four sheets with editable formulas and cached results. [Values only](khartoum/examples/Formula-lab-values.xlsx) and [PDF budget](khartoum/examples/Stable-budget.pdf) are also included. |

## Start the connected app

The packaged binaries run on x86-64 Linux with glibc 2.38 or newer. Unpack in a writable directory and run from the folder that contains this file. A prebuilt release needs no compiler, database daemon, cloud account or npm install.

```sh
./launch.sh --demo
```

Open [the demo](http://127.0.0.1:6390/_vault/app?demo=stable). The terminal prints the exact address. Stop with Ctrl+C. The demo persists between sessions. The [regular app](http://127.0.0.1:6389/_vault/app) uses port 6389. To select another port, use `./launch.sh --demo 7000` and follow the printed URL.

**Use a trusted local machine and disposable or backed-up data.** Vault binds to IPv4 loopback. SQL, the catalog, Redis and the simple HTTP key store have no authentication. Optional signing applies to the S3 interface only. Keep the port local. These are experimental, bounded implementations of selected client protocols.

## Follow a change

Start with the original demo data. The red book beside the worksheet controls opens the guide.

1. In **Sheet → Expenses**, enter `2500` in `D2`. The March total in `D10` becomes `$4,980`. The half-year total becomes `$30,235`.
2. Open **SQL → Live vs saved → Run query**. The saved CSV still has `1800`. The sheet has `2500`. The join reports a `700` difference.
3. Switch to **Sheet → Save to bucket**. Keep `horse-sheets/Expenses.csv`. Choose **Compare first** to see the six affected cells, close the report and choose **Save object**.
4. Run **Live vs saved** again. The difference is zero. Open **Buckets** to inspect or compare earlier versions.
5. Open **Redis → s3:horse-sheets → Consumer groups**. Create a group starting at all available entries. Choose **Read next** and open `Expenses.csv`. Select the finished delivery and choose **Acknowledge**. Other consumers’ assignments stay in place.
6. Try **SQL → Race results**. Change `Horses!B2` from `8` to `9` and rerun. The query reads compressed JSON Lines from the training bucket and uses the cell as its minimum age.

**F1** opens commands. **F6** and **Shift+F6** move between worksheet controls, the grid and the sheet tabs. **Alt+1** through **Alt+4** switch between Sheet, SQL, Buckets and Redis. Choose the red horse mark to open **Appearance**. A line such as `Blood / Compact / OpenMono / Strong` can be pasted into **Share settings** and previewed before applying.

## Where work lives

- Browser autosaves and local history belong to the current browser profile and origin. Export a **Khartoum workbook** to keep an independent copy. A portable HTML export includes the app. Review the options for macros, queries and embedded data before sharing.
- **Save to bucket** writes a particular object. Unsaved edits, browser-only workbooks and local history are outside the Vault backup. Export those separately.
- Vault's regular data lives in `vault/objects/`. The demo lives in `vault/khartoum-demo/objects/`. Supply `VAULT_DIR=/absolute/path` to use another parent directory. The launcher adds `khartoum-demo` in demo mode.
- Stop the service before maintenance. A backup needs a new destination. Restoring verifies the data and refuses an existing store. Use `--demo` consistently, or omit it throughout for a regular store.

```sh
./launch.sh --demo --check
./launch.sh --demo --backup ./budget-backup
./launch.sh --verify-backup ./budget-backup
VAULT_DIR="$PWD/recovered" ./launch.sh --demo --restore ./budget-backup
VAULT_DIR="$PWD/recovered" ./launch.sh --demo 6391
```

Use a different port for a fresh browser origin. A different port alone does not create a fresh Vault. To start a clean demo without touching either copy, use `VAULT_DIR="$(mktemp -d)" ./launch.sh --demo 6392`.

## Continue exploring

- [Worksheet, formulas, terminal and macros](khartoum/README.md)
- [Vault protocols, client examples, limits and recovery](vault/README.md)
- [Design workflow](khartoum/design/README.md)
- [Development and verification](DEVELOPMENT.md) for the source checkout

The terminal and the browser share a formula engine written in Blood. The browser runs its WebAssembly build locally. The engine lists 492 function names, including compatibility aliases. The worksheet adds named helpers for a total of 505 distinct names. Excel and Sheets compatibility is partial. Keep original workbooks, especially those with VBA, external data or advanced drawings.

## How fast is it?

Khartoum opened 400 XLSX files from SpreadsheetBench Verified in offline Chromium. The median open time was 105 ms. It matched every saved result in 118 of 126 comparable files. The [interactive report](benchmarks/report.html) includes all 400 import checks, 85 shared load tests and 45 edits. The [Excel workbook](benchmarks/Khartoum-Benchmarks.xlsx) recalculates the summaries from the original timings.

See the [measurement protocol and results](benchmarks/README.md) for LibreOffice Calc, HyperFormula and Khartoum. The [benchmark film](launch/output/Benchmarks/Khartoum-Benchmarks.mp4) uses the same measurements. Watch the [portrait cut](launch/output/Benchmarks/Khartoum-Benchmarks-Vertical.mp4) or [rebuild the film](launch/benchmark/README.md).
