// One classic program powers both the Vite site and downloadable workbooks.
// The latter must be able to re-export themselves without a server or React.
const fs = require("node:fs");
const path = require("node:path");
const {deflateSync} = require("node:zlib");

const scripts = [
  "core-state", "office-files", "office-worker", "office-convert", "compatibility", "compatibility-panel", "compatibility-version", "compare", "stream-groups", "codecs", "grid", "split-views", "split-panes", "table-references", "references", "function-spellings", "formula-language", "formula-language-panel", "r1c1", "dependencies", "numeric", "blood-model", "calculation", "precision-preview", "deferred", "audit", "evaluation", "formula-explanation", "explanation-panel", "watches", "trace", "arrows", "error-checking", "spill", "spill-space", "spill-move", "spill-review", "spill-panel", "data", "names", "name-manager", "function-inputs", "function-preview", "function-arguments", "argument-range", "formulas", "workbook",
  "selection", "status-bar", "blocks", "band-styles", "shift-cells", "special-cells", "special-panel", "legacy-arrays", "editing", "clipboard-style", "clipboard-write", "clipboard-html", "paste-rules", "paste", "paste-panel", "flash", "flash-panel", "fill-series", "fill-drag", "series-panel", "panels", "find", "formatting", "format-painter", "cell-layout", "cell-decorations", "format-fields", "format-cells", "cell-styles", "excel-styles", "cell-style-panel", "text-overflow", "text-runs", "excel-text", "rich-editor", "review", "workbook-statistics", "workbook-performance", "excel-review", "comment-editor", "review-panel", "conditional", "conditional-bars", "conditional-icons", "condition-thresholds", "condition-editor", "protection", "protection-panel", "excel-protection", "outline", "outline-ui", "excel-outline", "subtotals", "sort", "excel-sort", "filters", "filter-panel", "excel-filters", "advanced-filter", "advanced-panel", "data-form-source", "data-form", "excel-advanced", "analysis", "auto-sum", "quick-analysis", "quick-preview", "quick-panel", "analysis-tools", "analysis-summary", "analysis-tests", "analysis-series", "analysis-panel", "consolidate", "consolidate-panel", "saved-prices", "connected", "connected-panel", "text-files", "text-import", "checkboxes", "validation", "validation-panel", "pivots", "pivot-calculations", "pivot-filters", "pivot-show", "pivot-details", "pivot-pages", "pivot-groups", "pivot-axes", "pivot-report", "pivot-layout", "pivot-field-editor", "pivot-filter-editor", "pivot-editor", "pivot-arrange", "pivot-field-list", "navigation-index", "navigation-actions", "navigation-pane", "slicers", "slice-panel", "slice-drawing", "excel-slicers", "tables", "table-ui", "record-ui", "record-sheet", "live-summary", "cube-expression", "cube-model", "excel-model", "model-storage", "model-archive", "model-reports", "model-import", "model-import-panel", "cube-report", "cube-editor", "cube-panel", "forecast-sheet", "what-if", "what-if-ui", "scenarios", "solver-model", "solver-worker", "solver-results", "solver-panel", "excel-what-if", "workbook-links", "linked-snapshots", "link-source", "link-source-panel", "phonetic", "pictures", "picture-panel", "picture-drawings", "drawing-links", "form-controls", "control-panel", "control-view", "shapes", "shape-view", "shape-panel", "excel-shapes", "shape-writer", "excel-controls", "control-writer", "excel-pictures", "picture-writer", "sparklines", "spark-drawing", "spark-editor", "excel-sparks", "chart-links", "chart-sheets", "chart-types", "chart-pairs", "chart-circles", "chart-view", "chart-depth", "chart-surface", "chart-modern", "chart-modern-options", "chart-bins", "chart-distributions", "chart-hierarchy", "chart-statistics", "chart-axes", "chart-options", "charts", "excel-operators", "excel", "excel-tables", "excel-pivots", "excel-pivot-filters", "excel-pivot-groups", "pivot-writer", "slicer-writer", "excel-rules", "excel-rule-writer", "excel-validation", "excel-checkboxes", "excel-writer", "excel-chart-stats", "excel-chart-ex", "chart-ex-writer", "chart-fallback", "excel-chart-view", "excel-charts",
  "tabs", "sheet-group", "custom-views", "excel-views", "storage", "history", "history-compare", "history-panel", "macros", "db-worker", "portable", "sql-params", "database", "refresh", "transform-data", "profile-data", "analysis-data", "analysis-questions", "analysis-report", "analysis-view", "analyze-data-panel", "profile-panel", "formula-patterns", "sheet-links", "link-diagram", "snapshot-report", "snapshot-tables", "reconcile-report", "reconcile-panel", "reconcile-results", "link-report", "link-panel", "agent-table", "agent-rounding", "rounding-view", "rounding-panel", "agent-refresh", "agent-reconcile", "agent-versions", "change-references", "agent-change", "agent-restore", "agent-range", "agent-reference", "range-panel", "range-results", "change-calendar", "change-panel", "restore-panel", "restore-report", "change-report", "versions-panel", "versions-results", "versions-report", "agent-contract", "agent-read", "agent-links", "agent-dates", "agent-issues", "agent-investigation", "agent-recovery", "agent-formulas", "agent-preview", "agent-repairs", "agent-column", "agent-record", "agent-question", "agent-plan-checks", "agent-session", "agent-batch", "agent-batch-worker", "agent-batch-report", "agent-batch-panel", "agent-review", "agent-refresh-review", "agent-refresh-panel", "agent-worker", "agent-link-panel", "agent-plan-panel", "agent-table-panel", "agent-recipes", "agent-commands", "agent-command-panel", "agent-browser", "agent-issue-panel", "investigation-view", "investigation-panel", "agent-pattern-panel", "agent-column-panel", "agent-record-panel", "agent-answers", "agent-rephrase", "agent-ask-panel", "agent-panel", "agent-date-panel", "agent-clock-panel", "query-language", "query-calendar", "query-steps", "query-split", "query-requests", "query-compile", "query-writer", "query-advanced", "query-tables", "excel-queries", "power-query-package", "power-query-export", "transform-worker", "transform-calendar", "transform-files", "transform-navigator", "query-input-tables", "query-reconnect", "query-file-dialog", "transform-sources", "transform-conditions", "transform-controls", "transform-editor",
  "sample", "tack-room", "grandstand", "steeplechase", "box-office", "weekend", "matinee", "projector", "continuity", "turnstile", "penny", "encore", "intermission", "standby", "nightfall", "loan-planner", "example-library", "walkthroughs", "studio", "studio-session", "connections", "sql-forms", "sql-view",
  "sql-studio", "query-descriptors", "s3-client", "s3-select", "object-sql", "object-tags", "notifications",
  "transfers", "buckets", "redis", "stream-view", "live", "shell", "appearance",
  "page-settings", "excel-pages", "excel-page-images", "page-images", "header-footer", "print-layout", "print", "page-breaks", "page-break-layer", "workspace", "worksheet"
];
const styles = ["palette", "style", "agent", "issues", "investigation", "rounding", "versions", "changes", "range-results", "history", "explanation", "sheet-links", "analysis-data", "profile", "data-form", "loan-planner", "studio", "shell", "workspace", "appearance",
  "status-bar", "split-panes", "sheet-group", "office-files", "compatibility", "shift-cells", "compare", "stream-groups", "selection", "names", "tables", "pivot-field-list", "navigation-pane", "sparklines", "conditions", "format-cells", "cell-styles", "workbook-statistics", "advanced", "slicers", "pictures", "objects", "chart-sheets", "outline", "audit", "review", "connected", "text-import", "transform", "example-library", "walkthroughs", "print", "page-breaks", "quick-analysis", "function-arguments"];
for(const entries of [scripts,styles])if(new Set(entries).size!==entries.length)throw Error("Duplicate worksheet module in pack list.");
const resolve = file => path.resolve(__dirname, file);
const read = file => fs.readFileSync(resolve(file), "utf8");
const bytes = file => fs.readFileSync(resolve(file));
const encode = data => data.toString("base64");
const compress = data => encode(deflateSync(data, {level: 9}));

// The small standalone React source distribution keeps the inputs that
// normally live outside web/ in runtime/ so npm ci works from its root.
const runtime = file => fs.existsSync(resolve("runtime/"+path.basename(file)))
  ? "runtime/"+path.basename(file) : file;

function engines() {
  const sheet = runtime("../engine.wasm"), sql = runtime("../../vault/vault.wasm");
  if (fs.existsSync(resolve(sheet)) && fs.existsSync(resolve(sql))) {
    return {sheet: encode(bytes(sheet)), sql: compress(bytes(sql))};
  }
  // The generated Wasm files are gitignored. A checkout can still build the
  // site using just the two binary payloads in the shipped offline app.
  const fallback = resolve("../Khartoum.html");
  const source = fs.existsSync(fallback) ? read(fallback) : "";
  const a = source.match(/new WebAssembly\.Module\(\s*Uint8Array\.from\(atob\("([A-Za-z0-9+/=]+)"\)/);
  const b = source.match(/databaseModule\?\?=WebAssembly\.compile\(Codec\.unzlibSync\(fromBase64\("([A-Za-z0-9+/=]+)"\)/);
  if (!a || !b) throw Error("Missing Blood engines. Build with khartoum/build-web.sh or use the React source archive.");
  return {sheet:a[1], sql:b[1]};
}

function compile() {
  const wasm=engines();
  // The editable pane keeps the original ids. Its companions use the same
  // rendering rules and keep those ids unique for focus and accessibility.
  const css=styles.map(file=>read(file+".css")).join("\n")
    .replace(/#(grid|canvas|charts|pageBreakLayer|viewport)(?![\w-])/g,':is(#$1,.split-$1)').replace(
    /url\("(fonts\/[^"]+\.woff2)"\)/g, (_,file)=>'url("data:font/woff2;base64,'+encode(bytes(file))+'")'
  );
  const program=scripts.map(file=>read(file+".js")).join("\n");
  const assets={
    "/*STYLES*/":css,
    "/*SCRIPT*/":program,
    "MARK_ICON":"data:image/svg+xml;base64,"+encode(bytes("mark.svg")),
    "/*LICENSE*/":read("lucide-license.txt"),
    // Normalize the upstream license before compressing the export prefix.
    "/*FONTS*/":["Anton","OpenMono"].map(f=>read("fonts/"+f+"-OFL.txt").replace(/\r\n/g,"\n")).join("\n").replaceAll("--","- -"),
    "BRAND_SVG":JSON.stringify(read("mark.svg")+read("wordmark.svg")),
    "MACRO_EXAMPLE":JSON.stringify(read(runtime("../automate.khm"))),
    "TICKET_SALES_MACRO":JSON.stringify(read(runtime("../ticket-sales.khm"))),
    "EXAMPLE_PAYLOADS":JSON.stringify(Object.fromEntries(
      [...["Gatehouse","Paddock","Silks","Formula-lab","Matinee-Revised"].map(name=>[name,compress(bytes(runtime("../examples/"+name+".khartoum")))]),
       ["Marquee.xlsx",encode(bytes(runtime("../examples/Marquee.xlsx")))]]
    )),
    "FUNCTION_INDEX":read("function-data.json").replaceAll("</","<\\/"),
    "ICON_DATA":read("icons.json"),
    "BATCH_READER_DATA":compress(require(resolve("reader-build.cjs")).workerSource(scripts)),
    "VAULT_WASM":wasm.sql,
    "WASM_BASE64":wasm.sheet,
    "/* Blood license */":"/*\n"+read(runtime("../../vault/blood-license.txt")).replaceAll("*/","* /")+"*/"
  };
  let html=read("worksheet.html");
  for(const [key,value] of Object.entries(assets)){
    if(!html.includes(key))throw Error("Missing worksheet template token "+key);
    html=html.replaceAll(key,()=>value);
  }
  const snapshot=html.indexOf('<script id="kh-snapshot"');
  if(snapshot<0||html.split("STANDALONE_PREFIX_DATA").length!==2)throw Error("Missing export template");
  return html.replace("STANDALONE_PREFIX_DATA",compress(html.slice(0,snapshot)));
}
module.exports={compile,engines,scripts};
if(require.main===module){
  const target=fs.existsSync(resolve("runtime/engine.wasm"))?"Khartoum.html":"../Khartoum.html";
  fs.writeFileSync(resolve(target),compile());
}
