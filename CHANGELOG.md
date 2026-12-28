# Khartoum changelog

[Open Khartoum](https://khartoum.jcgarzar.workers.dev/) · [Check a workbook](khartoum/docs/compatibility.md) · [Agent guide](khartoum/docs/agent.md) · [All commits](https://github.com/juancgarza/khartoum/commits/main/)

Dates follow the commits in UTC. The links below open the current app. Save any work you have open before loading a guide. Each guide uses its own sample and local library.

## 2026-12-28 · Follow a number back to its source

### Try it in the worksheet

| Open a guide | What to try |
|---|---|
| [Investigate](https://khartoum.jcgarzar.workers.dev/?try=investigate) | Follow 13 errors to a shared exchange rate. Test three rates against a $4,380 receipt, review the proposed edit, then undo it. |
| [Ask](https://khartoum.jcgarzar.workers.dev/?try=ask) | Look up receipt `VS-1002` and ask what five seats would cost. Check the $120 result on a copy before changing the $48 sale. |
| [Precision](https://khartoum.jcgarzar.workers.dev/?try=precision) | See why three fees of $0.825 can add up to either $2.48 or $2.49. |
| [Spills](https://khartoum.jcgarzar.workers.dev/?try=spills) | Find what blocks the seating list. Move the formula and keep the ticket stubs. |
| [Compare orders](https://khartoum.jcgarzar.workers.dev/?try=changes) | Match receipts after a sort and find a formula replaced by its current value. |

Choose **Guide** for [all 13 walkthroughs](khartoum/docs/agent.md#try-an-example-in-your-browser). A link opens an example. You decide when to run a check or apply a change.

### Excel workbooks

- **Calculate.** The native Blood evaluator grew from 492 to 525 function names, including aliases. The worksheet offers 538 entries with its helpers. Build a formula one argument at a time, inspect array results and trace references across sheets. See the [formula guide](khartoum/docs/excel.md#calculate-and-debug-formulas).
- **Edit.** Group sheets for a single edit across months, save custom views, compare distant cells, fill table columns, use **Alt+=** for totals and **Ctrl+Q** for Quick Analysis.
- **Refresh.** Combine monthly files, preview the effect of refreshing a report, resolve workbook links from saved inputs and inspect the data behind a PivotTable. [Try House Close](khartoum/docs/excel.md#combine-monthly-excel-files).
- **Review.** Compare saved Excel results with a fresh calculation, test date and region choices, and check an exported XLSX by reopening it in memory. Start with [Check your own workbook](khartoum/docs/compatibility.md#check-your-own-workbook).
- **Fixes.** A spill beyond the worksheet edge now reports how far it extends and keeps its Excel metadata on export. `TEXT` recognizes Swedish calendar masks such as `ÅÅÅÅ`. `INDIRECT("!B2")` resolves on the calling sheet. Table row references and dynamic array formulas have updated [example files](khartoum/examples/).

**Before exporting with precision as displayed**, save a `.khartoum` copy. This option affects the whole workbook. An XLSX export can permanently round the original inputs. [How precision works](khartoum/docs/excel.md#precision-as-displayed).

### Local agent workbench

- [Try three exchange rates](https://khartoum.jcgarzar.workers.dev/agent/) or [download the agent starter](https://khartoum.jcgarzar.workers.dev/agent/Khartoum-Agent-Starter.zip). The ZIP includes the offline worksheet, examples, checks and a command-line reader. See [the SHA-256 checksum](https://khartoum.jcgarzar.workers.dev/agent/SHA256SUMS.txt).
- Explore a workbook in **Review → Tool session…**, ask about a sale, trace a result or compare versions. Reconcile tables, check broken formula patterns and test a target against allowed inputs.
- Preview changes on a copy, compare the results to your checks and inspect the proposed edits. The worksheet rechecks the proposal before applying it. Undo returns to the previous state.
- Run [local commands, recipes or an MCP client](khartoum/docs/agent.md) against files you choose. The file reader starts read-only. Formula proposals need a separate permission. The guided examples work without a model or API key.

### One Horsepower

[Watch One Horsepower](https://khartoum.jcgarzar.workers.dev/changelog/#one-horsepower) with optional English captions. [Download the playable worksheet](https://khartoum.jcgarzar.workers.dev/changelog/One-Horsepower.zip) and open `One-Horsepower.html` on a desktop computer. Set `B2` to `0` to freeze the gallop, `-1` to run backwards or `8` to pick up speed. The ZIP also contains the formulas in Excel and Khartoum formats.

The [36-second Bloodshot film](launch/output/Horsepower/One-Horsepower-X.mp4) includes a [vertical cut](launch/output/Horsepower/One-Horsepower-Vertical.mp4), captions and the [workbook that drives the gallop](launch/output/Horsepower/One-Horsepower.xlsx). The [standalone player](launch/output/Horsepower/One-Horsepower.html) uses the original film build.

[Agent starter](https://github.com/juancgarza/khartoum/commit/0a0a599b0ca8d782c5361eae7156fa9ce87e0ede) · [Workbook and agent changes](https://github.com/juancgarza/khartoum/commit/c7508542516dcaa9f6079a3938d28c798bcbb1f6) · [Guide links](https://github.com/juancgarza/khartoum/commit/f1d750851802a322f1a0969dc90c11b894813266) · [Formula fixes](https://github.com/juancgarza/khartoum/commit/237b6519cc351af47f8cc500bbda2fded1de0b21) · [Film](https://github.com/juancgarza/khartoum/commit/b9e36035fcdf8a9934f8c4a6dd7cbdfc3dde4e0e)

## 2026-12-25 · Explore the benchmark

- Published a [48-second film and interactive results](https://khartoum.jcgarzar.workers.dev/benchmarks/) with links to individual workbook cases. Added a portrait cut.
- Documented the [combined Cloudflare release](khartoum/web/README.md#cloudflare) for the worksheet, films and benchmark files.

[Changes for December 25](https://github.com/juancgarza/khartoum/compare/a3148c630d1df1e5f3ac5b2b0472ffbdcd0c2b18...7aea6c6b9a28065c30db5201238ccd687d69b0e8)

## 2026-12-24 · First public release

- Launched the React and Vite worksheet, a self-contained [offline app](khartoum/Khartoum.html) and the local [Vault demo](README.md#follow-a-change) with SQL, object versions and Redis events.
- Moved browser calculation to the same Blood engine as the terminal through WebAssembly and improved range evaluation.
- Replayed 400 SpreadsheetBench Verified files. Compared open and edit times with LibreOffice Calc and HyperFormula on cases with matching results. Published the [method and data](benchmarks/README.md) and a short film.

[First release](https://github.com/juancgarza/khartoum/commit/8ba4a71192de3978e8cac44676f97caf447d3559) · [Blood on the web](https://github.com/juancgarza/khartoum/commit/cebc9c2ac06293bbd7b8b78e4efa235fae3016e1) · [First benchmark](https://github.com/juancgarza/khartoum/commit/f55ea99f44db1deca934b9dbeaf77baaf0b308a0)
