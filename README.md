# Khartoum

**Horse Sheets in Blood.** A spreadsheet written in Blood, with an offline worksheet, a SQL workbench, object storage and a Redis console. Edit a figure once and follow it through a formula, a query, an object version and an event.

| Start here | What opens |
|---|---|
| [Live worksheet](https://khartoum.jcgarzar.workers.dev/) | Open the React app on Cloudflare. Try **Review → Tool session… → Start local session** and enter `/overview`. Your workbook stays in this browser. |
| [Changelog](CHANGELOG.md) | [Open the release notes](https://khartoum.jcgarzar.workers.dev/changelog/), [download the PDF](https://khartoum.jcgarzar.workers.dev/changelog/Khartoum-Changelog.pdf) or [watch One Horsepower](https://khartoum.jcgarzar.workers.dev/changelog/#one-horsepower). |
| [Investigate 13 errors](https://khartoum.jcgarzar.workers.dev/?try=investigate) | Compare three possible exchange rates with a cashier’s receipt. Review one edit and undo it. |
| [Explain a one-cent difference](https://khartoum.jcgarzar.workers.dev/?try=precision) | Compare ticket fees under two precision settings. Select **Guide** to explore all 13 walkthroughs. |
| [How does it compare with Excel?](https://khartoum.jcgarzar.workers.dev/compatibility/) | [Look up a function](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/XLOOKUP), [check the functions in your own file](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/file) or [review the agent’s proposed repairs](https://khartoum.jcgarzar.workers.dev/compatibility/#recovery). |
| [Watch the film and explore 400 workbooks](https://khartoum.jcgarzar.workers.dev/benchmarks/) | Compare Khartoum, LibreOffice Calc and HyperFormula. Download the data or follow a case from the film. |
| [Khartoum.html](khartoum/Khartoum.html) | The offline workbook. Save the file and open it in a modern browser. Includes formulas, macros and embedded SQLite. |
| [What’s blocking the seating list?](khartoum/docs/agent.md#inspect-a-spill) | Follow a `#SPILL!` error in [Standby](khartoum/examples/Standby.xlsx). Preview a new location, check $432 and keep the original stubs. |
| [Why did 13 cells break?](khartoum/docs/agent.md#trace-issues) | Trace four paths to a receipt in [Intermission](khartoum/examples/Intermission.xlsx). Test a shared exchange rate against the cashier’s $4,380 total before applying one edit. |
| [Why did the theater keep less?](khartoum/docs/agent.md#why-did-the-theater-keep-less) | Follow a $120 shortfall to three changed inputs. [Check the evidence in Excel](khartoum/examples/Encore-Evidence.xlsx) or ask Blood to find the fewest edits that reach $1,200. |
| [Run the agent locally](https://khartoum.jcgarzar.workers.dev/agent/) | [Download the starter ZIP](https://khartoum.jcgarzar.workers.dev/agent/Khartoum-Agent-Starter.zip). Extract it and open `Khartoum.html` or use the included CLI with Node.js 20.19 or later. |
| [Agent workbench](khartoum/docs/agent.md) | Check a workbook, compare scenarios and replay a saved recipe. Connect a local model or an MCP client to a file you choose. |
| [React and Vite](khartoum/web/README.md) | Install with `npm ci` in `khartoum/web`. Run `npm run dev` or deploy `dist/` after `npm run build`. |
| [Cloudflare](khartoum/web/README.md#cloudflare) | From the full Git checkout, run `sh launch/benchmark/release.sh both publish` to deploy the worksheet, films and results. The Pages ZIP and `npm run deploy:cloudflare` publish the worksheet alone. |
| `./launch.sh --react --demo` | The React interface connected to local Vault. The Linux archive includes the build. |
| `./launch.sh --demo` | The connected app with a sample database, three buckets, a versioned budget, saved queries and Redis events. |
| `./launch.sh` | A separate persistent store for your own work. |
| [Design sandbox](khartoum/design/review/play.html) | A smaller, self-contained version of the interactive design frame. Uses disposable sample data. |
| [Formula lab](khartoum/Formula-lab.xlsx) | Four sheets with editable formulas and cached results. [Values only](khartoum/examples/Formula-lab-values.xlsx) and [PDF budget](khartoum/examples/Stable-budget.pdf) are also included. |

## Try a workbook

Open the offline worksheet, click the workbook name and choose **Example gallery**. The examples include a forecast you can test against known bookings, an interactive ticket order, sales reports and a saved Solver model. The [workbook guide](khartoum/docs/excel.md) includes several short exercises.

| Open a file | First edit |
|---|---|
| [Projector](khartoum/examples/Projector.xlsx) | Change `Plan!G5` from `100` to `250`. The payment count drops from 50 to 39. [Build a loan schedule](khartoum/docs/excel.md#compare-two-payment-plans). |
| [House Close](khartoum/examples/House-Close.xlsx) | Change `TicketInput!D2` to `12`, then **Data → Refresh All**. Sales rise to $1,586. [Rebuild the report from two monthly Excel files](khartoum/docs/excel.md#combine-monthly-excel-files). |
| [House Close with a pending change](khartoum/examples/House-Close-Stale.xlsx) | Choose **Data → Preview refresh…**. [Check the $36 change](khartoum/docs/agent.md#review-a-refresh) before updating the report. |
| [Intermission](khartoum/examples/Intermission.xlsx) | Select `Statement!E5`. Choose **Review → Trace issues…** to follow the errors across two sheets. [Try both rates](khartoum/docs/agent.md#trace-issues). |
| [Encore](khartoum/examples/Encore.xlsx) | Select `Settlement!E5`. Choose **Review → Explain a change… → Use earlier Encore**. [Try a $1,200 target](khartoum/docs/agent.md#reach-a-target) while keeping the current contract. |
| [Matinee, revised](khartoum/examples/Matinee-Revised.xlsx) | Select `Orders!E22`. Choose **Review → Compare records… → Use original Matinee**. [Find a change hidden by a sort](khartoum/docs/agent.md#compare-records-after-a-sort) and an overwritten formula that still shows $54. [Excel report](khartoum/examples/Matinee-Changes.xlsx). |
| [Penny](khartoum/examples/Penny.xlsx) | [Compare both calculations](khartoum/docs/excel.md#precision-as-displayed) under **Data → Calculation options…**. Select `E9:E11` and choose **Review → Check rounding…**. [Explain a one-cent difference](khartoum/docs/agent.md#find-the-extra-cent) and preview a billed column that keeps the original fees. |
| [Marquee](khartoum/examples/Marquee.xlsx) | Choose **Data → Workbook links… → Review saved sources…**. [Recover a $2,924 theater settlement](khartoum/docs/agent.md#reconnect-missing-workbooks-from-saved-inputs) from the values stored in the XLSX. |
| [Turnstile](khartoum/examples/Turnstile.xlsx) | Choose **Review → Reconcile tables…**. [Find two $96 errors](khartoum/docs/agent.md#match-ticket-sales-to-deposits) hidden by matching totals and check a split deposit. |
| [Continuity](khartoum/examples/Continuity.xlsx) | Select `D9:G20` and choose **Review → Check formula patterns…**. [Review three repairs](khartoum/docs/agent.md#find-a-broken-formula) and close a $360 gap. |
| [Matinee](khartoum/examples/Matinee.xlsx) | Change the gold cell `B5` to `4`. Choose **Data → Refresh All** to see how much larger parties spent. [Check the seven-day report](khartoum/docs/excel.md#refresh-the-box-office-report). |
| [Weekend](khartoum/examples/Weekend.xlsx) | Select `B2:E8` and press **Alt+=**. Check the 2,540 tickets in `E8`. Undo, select `A1:D7` and press **Ctrl+Q** to [compare venues](khartoum/docs/excel.md#quick-analysis-in-one-minute). |
| [Playbill](khartoum/examples/Playbill.xlsx) | Click **Jan**, Shift-click **Mar**, enter `10%` in `B5`, then click **Quarter**. Net receipts rise from $925,168.64 to $947,095.20. Try **View → Custom views** to switch to the print layout. |
| [Steeplechase](khartoum/examples/Steeplechase.khartoum) | Choose **Data → Solver → Solve**. Review the proposed ticket allocation and its $13,330 margin. [Check the solution](khartoum/docs/analysis.md#allocate-seats-with-solver). |
| [Paddock](khartoum/examples/Paddock.xlsx) | Enter `80%` in `Forecast!H3`. The interval narrows around the expected number of bookings. [Test a forecast](khartoum/docs/forecasting.md). |
| [Grandstand](khartoum/examples/Grandstand.xlsx) | Choose **Tack** in `B2`. Check the $11,348 total. Double-click a PivotTable amount to see the underlying orders. |
| [Box Office](khartoum/examples/Box-Office.khartoum) | Move the party slider to six, select a stand and print the receipt. |

Use **View → Formula language…** to [type and translate formulas](khartoum/docs/formula-language.md) in English, Spanish, French, German, Brazilian Portuguese, Italian or Dutch.

For your own Excel file, use **Export → Excel compatibility…**. Compare the original saved results with Khartoum's calculations, test an XLSX copy and inspect changes before downloading. See [file support, measured compatibility and limits](khartoum/docs/compatibility.md). To inspect the checks yourself, open [Compatibility.xlsx](khartoum/examples/Compatibility.xlsx) and choose a group in `Overview!B2`.

### Ask about a table

In **Matinee**, go to `Orders!C3`, choose **Data → Analyze data…** and ask `Which Section had the highest Gross?`. Follow the Stalls bar to its seven orders, or insert the PivotTable and chart. [Try more questions](khartoum/docs/excel.md#ask-about-a-table-with-analyze-data), including Spanish, or [repeat two questions](khartoum/examples/Matinee-Analysis.khrecipe.json) in **Agent → Recipes**. The questions and [cell checks](khartoum/docs/agent.md#detect-changed-values) run locally without a model.

### Find the source of a number

Choose **Audit → Worksheet relationships…**. In Matinee, follow **Daily → Matinee** to see how `Daily!D2:D8` supplies the total of 95 tickets. [Check the same links and total from a terminal](khartoum/docs/agent.md#which-sheets-feed-the-report).

### Review a change with an agent

[Try three rates against a receipt](https://khartoum.jcgarzar.workers.dev/agent/). Extract the starter and run the following commands inside `Khartoum-Agent`. The first finds a common input. The second replays the proposed edit on a copy and checks the result. Neither command modifies the file.

```sh
node khartoum.cjs --formulas --verify examples/Intermission.xlsx run examples/Intermission-Investigate.khrecipe.json
node khartoum.cjs --formulas --verify --require-pass examples/Intermission.xlsx review examples/Intermission.khplan.json examples/Intermission.khrecipe.json
```

**When did E5 change?** Open **Review → Show changes…**. [Select a saved interval](khartoum/docs/agent.md#when-did-the-result-change) and explain a change even if the first and last results agree.

[Compare two Excel files](khartoum/docs/agent.md#compare-a-block-first) by address. Pick a changed result and follow the formula to its inputs. Ask `Can we get E5 back to at least $1200?`. Blood tests the combinations in both versions. Review the [candidate ranking](khartoum/examples/Encore-Target.xlsx), check the proposed values on a copy and choose whether to apply them.

[Ask Khartoum](khartoum/docs/agent.md#ask-khartoum) about a ticket sale. Open **Matinee**, select `Orders!E3` and choose **Review → Ask Khartoum… → Try the receipt walkthrough**. Look up the receipt, try five seats, and verify the $120 total before you change anything. Works offline without a model.

Why did a $240 sale leave the house with $288? Open [Continuity](khartoum/examples/Continuity.xlsx), select `Shows!G18` and choose **Audit → Explain formula…**. Follow the 20% fee through the calculation or [replay the explanation on the reviewed file](khartoum/docs/agent.md#why-is-the-house-keeping-288-on-a-240-sale).

Choose **Review → Tool session…** on the Orders sheet in Matinee. Start a local session and try `/read_range Orders!C3:E3`. [Replay the commands or allow browser requests](khartoum/docs/agent.md#run-commands-in-the-open-worksheet) in a browser with WebMCP. Browser requests require your approval before sharing each result.

[Add a calculated column](khartoum/docs/agent.md#what-would-we-keep-after-a-20-fee) to Matinee. Preview a 20% deduction across 22 orders, run the independent checks and inspect the net receipts before changing any cells.

Open **Projector** in the [offline worksheet](khartoum/Khartoum.html), then **Review → Agent workbench… → Compare Plan!G5**. Try **Review 250**. You can check the earlier payoff and interest savings before applying anything. **Add to recipe** saves the comparison steps to run again without a model. [Try the agent examples](khartoum/docs/agent.md) or connect an MCP client.

[Test a proposal](khartoum/docs/agent.md#check-a-proposal-before-applying) with a separate recipe in **Agent → Review proposal**. Turnstile passes 8 of 10 checks now and 10 of 10 with the proposed ticket counts. You can inspect both results before deciding whether to apply the edit.

For a batch review, [check both versions of Continuity](khartoum/docs/agent.md#run-a-recipe-across-files). The [Excel report](khartoum/examples/Continuity-Report.xlsx) shows what the three repairs fixed and which results repeated in a fresh session.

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

The terminal and the browser share a formula engine written in Blood. The browser runs its WebAssembly build locally. The engine lists 525 function names, including compatibility aliases. With named helpers the worksheet offers 538 distinct names. The Blood evaluator handles formulas and the Solver algorithms. The browser handles workbook files, editing, charts and reports. Excel and Sheets compatibility is partial. Keep original workbooks, especially those with VBA, external data or complex drawings.

## Will it work with my spreadsheet?

[Search the compatibility report](https://khartoum.jcgarzar.workers.dev/compatibility/) or download the [offline page](benchmarks/compatibility.html). Paste a nested formula to look up its functions locally, or try `BESSELI` to see a disagreement with Excel and `RAND` to see what the benchmark skipped. A worksheet can have additional dependencies, settings and unsupported features. The [workbook guide](khartoum/docs/compatibility.md#check-your-own-workbook) shows how to test your own copy.

[Open the live sheet](https://khartoum.jcgarzar.workers.dev/scorecard/) or [download the offline ZIP](https://khartoum.jcgarzar.workers.dev/compatibility/Khartoum-Compatibility.zip). Change `Lookup!B2` to a function name. The answer appears directly below it. You can also download the [Excel workbook](khartoum/examples/Compatibility.xlsx) or [Khartoum file](khartoum/examples/Compatibility.khartoum). Switch to **Archive** for 5,455 distinct files or **Recovery** for 146 copies with one deliberately changed input. Use `Recovery!B2` to separate workbooks that already had issues or incomplete checks.

## How fast is it?

In the [published timing study](benchmarks/README.md), the build used for that study opened 400 XLSX files from SpreadsheetBench Verified in offline Chromium. Those timings and match counts are historical. The [current compatibility run](benchmarks/results/parity.json) is untimed. The published median open time was 105 ms. The earlier build matched every saved result in 118 of 126 comparable files. The [interactive report](benchmarks/report.html) includes all 400 import checks, 85 shared load tests and 45 edits. The [Excel workbook](benchmarks/Khartoum-Benchmarks.xlsx) recalculates the summaries from the original timings.

See the [measurement protocol and results](benchmarks/README.md) for LibreOffice Calc, HyperFormula and Khartoum. The [benchmark film](launch/output/Benchmarks/Khartoum-Benchmarks.mp4) uses the same measurements. Watch the [portrait cut](launch/output/Benchmarks/Khartoum-Benchmarks-Vertical.mp4) or [rebuild the film](launch/benchmark/README.md).
