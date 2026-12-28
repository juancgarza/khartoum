# Deploy Khartoum with React and Vite

This folder is the JavaScript project. In the full repository it lives at `khartoum/web`. In the React source ZIP it is the top-level folder containing `package.json`. The source ZIP includes the compiled Blood engines. No cloud credentials, compiler or database server are needed for a static build.

## Cloudflare

The public site also serves the [changelog and short film](https://khartoum.jcgarzar.workers.dev/changelog/), the [agent starter](https://khartoum.jcgarzar.workers.dev/agent/), [current compatibility report](https://khartoum.jcgarzar.workers.dev/compatibility/) and [benchmark film and timing comparison](https://khartoum.jcgarzar.workers.dev/benchmarks/). To preserve those pages when updating the live Worker, follow the [release instructions](https://github.com/juancgarza/khartoum/blob/main/launch/benchmark/README.md#publish-to-cloudflare) and run `sh launch/benchmark/release.sh both publish` from the repository root. The standalone worksheet commands and ZIP below publish only the application and replace other static assets on the selected Worker.

**Publish from the dashboard.** For [Pages Direct Upload](https://developers.cloudflare.com/pages/get-started/direct-upload/), use `Khartoum-cloudflare-pages.zip` as downloaded. In the [Cloudflare dashboard](https://dash.cloudflare.com/), open **Workers & Pages → Create application**. In the Pages section choose **Get started → Drag and drop your files**. Pick a project name, upload the ZIP and select **Save and Deploy**. Open the resulting `pages.dev` address. On subsequent releases, create a deployment in that same project to keep the site's address and browser autosaves.

**Deploy automatically from Git.** Choose [Pages Git integration](https://developers.cloudflare.com/pages/get-started/git-integration/) when creating the project. Switching a Direct Upload project to Git requires a new project. Commit the extracted React source ZIP to a repository, or use the complete checkout with the offline workbook included.

| Pages build setting | Value |
|---|---|
| Root directory | Repository root for the React source ZIP, `khartoum/web` for the complete checkout |
| Framework preset | None |
| Build command | `npm run build:cloudflare` |
| Build output directory | `dist-cloudflare` |

**Deploy from the terminal.** For [Workers Static Assets](https://developers.cloudflare.com/workers/static-assets/get-started/), use Node 22.19 or later in the 22 series. From the folder containing this package run the following to preview on your own machine. The first run downloads the pinned Wrangler CLI.

```sh
npm ci
npm run preview:cloudflare
```

Stop with Ctrl+C. Choose a new Worker name or one you intend to update. Sign in and publish with these commands, replacing `my-khartoum` with that name.

```sh
npx wrangler@4.177.0 login
npm run deploy:cloudflare -- --name my-khartoum
```

To update an existing Pages project from the terminal, use `npm run deploy:pages -- --project-name my-khartoum` with your Pages project name. Both deployment commands rebuild first. Publish only `dist-cloudflare`. It contains the worksheet, a custom 404 page and a [headers file](https://developers.cloudflare.com/pages/configuration/headers/) with hashes for the exact scripts in this build. Keep these files together. Disable any HTML or script rewriting on this site. The policy blocks connections to remote services.

**Check a deployment.** Enter `2500` in Expenses cell `D2`. Confirm that `D10` shows `$4,980`, reload to check the autosave, and open SQL to see the local query results. Use Export to keep your work before changing domains. To run browser checks on both Cloudflare runtimes locally, install Chromium as described under Development and run `npm run test:cloudflare`. No login is needed for those tests.

## Other static hosts

The generic `Khartoum-static.zip` contains `index.html`. Extract it into an empty folder and drag that folder onto [Netlify Drop](https://app.netlify.com/drop). You can also upload the file to a static host as the site's index. Use HTTPS and enable gzip or Brotli compression. All application assets are included in the document. No URL rewrite rules are needed.

## Build your own

Use Node 22.12 or later in the Node 22 series and npm. From this folder run the following.

```sh
npm ci
npm run dev
```

Open the address Vite prints. Stop development with Ctrl+C. To build and check the production output, run the following.

```sh
npm run build
npm run preview
```

For a Git-based deployment, choose the folder containing this package as the project root, `npm run build` as the build command and `dist` as the publish directory. The final output is one self-contained `dist/index.html`. Publish only that directory. Use a trusted origin dedicated to this app. It uses inline scripts, inline styles, data URLs for fonts, WebAssembly and blob workers. If your host sets restrictive content policies, test those features first.

## What is online

Every visitor gets a separate workbook in their browser. For a guided test, open `?try=investigate` at the deployed root. **F1 → Guided examples** lists the built-in examples. Each link has its own local saves. **Guide → Main worksheet** takes you back to your usual workbooks. F1 opens the command palette. Try `D2` and enter `2500` to recalculate the sample budget. The formulas, charts, macros, Excel import and export, and embedded SQL run locally. Autosaves are per browser and origin. Sites under the same origin can share browser storage, including across different paths. Download a workbook before switching devices or changing domains. Use **Export → Portable workbook (.html)** to send an editable snapshot. It includes the standalone controls and engine.

### Exercise a new build

1. In the workbook menu choose **Example gallery…**. The preview calculates from the selected workbook. Open **Steeplechase**, then **Data → Solver… → Solve**. Expect an allocation of 145, 110 and 35 seats. Applying it raises the additional margin to $13,330.
2. Try **Box Office**. Set the guest count to six and check the $421.20 price. Open **Prices** to check the chart, then return to **Ticket** and open **Print / PDF…**.
3. Choose **Export → Excel compatibility… → Test XLSX**. Inspect the results and the workbook features table, then download the tested file. Reopen it and check the controls again.

Khartoum runs the Blood evaluator and Solver locally. Native Excel files use the worksheet's own OOXML code. Older binary workbooks and OpenDocument files use a separate local conversion worker containing a modified SheetJS CE 0.20.3 reader. The installation downloads its pinned tarball from `cdn.sheetjs.com`. Hosted workbooks do not download it at runtime. Excel VBA, ActiveX execution and server-side collaboration are unavailable. Imported formulas that refer to external data may need local sources. The Cloudflare static policy restricts remote requests.

## Connected mode in the full Linux package

From the folder containing `launch.sh` run `./launch.sh --react --demo` for the seeded demo, or `./launch.sh --react` for a separate regular store. Open the URL printed by Vault. The Linux package supplies the compiled site, the Blood server and sample data. Frontend updates take effect on reload after `npm run build`.

Keep Vault on loopback on a trusted machine. The SQL database, Redis, catalog and HTTP key store have no account authentication. Optional signing covers only S3. Do not expose Vault through a public port or proxy. Static hosting does not connect visitors to your machine or provide shared editing.

## Worksheet tool sessions

Under **Review → Tool session…** choose **Start local session**. Enter `/overview` or `/read_range Expenses!D2:D10` and choose **Replay**. Commands run in the same Blood engine as the worksheet.

On compatible browsers, optional [WebMCP](https://developer.chrome.com/docs/ai/webmcp) access exposes only the tools you select. Browser access is off until you choose **Allow requests** in a session. Each result waits for review. The agent may send approved results to its provider. Local commands remain available without WebMCP.

## Development

The worksheet uses Khartoum's Blood WebAssembly module for formula parsing, calculation, spills, conditional expressions and macro evaluation. `blood-model.js` provides typed cell access. `numeric.js` retains per-workbook arrays for Blood's compiled numeric programs. The JavaScript workbook layer handles view state and XLSX packaging.

In the full checkout, `npm run test:numeric` compares compiled and general calculations. `npm run test:reference` checks typed outputs against a development-only oracle. The editable React archive excludes those checks and their oracle. Both the app and the source archive retain the MIT notice for the static function descriptions.

React owns the workspace bar, command palette and worksheet tabs in `react/main.jsx`. The grid, calculations, macros and database workers use the same program as the offline workbook. `pack.cjs` assembles that program. `vite.config.mjs` embeds the production React module and license notices. React component changes use Vite during development. Classic worksheet source changes trigger a page reload.

Install Chromium with `npx --no-install playwright-core install chromium` or set `CHROME` to a Chromium executable. Run `npm run build` then `npm run test:site` to exercise root and nested paths, a phone layout, autosave, the command palette, embedded SQL, standalone exports and the development server. In the full repository, `REACT_SITE=1 node suite.cjs demo workspace macros guide playbill box-office` also exercises the local service with React.
