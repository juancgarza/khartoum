'use strict';
const fs=require('node:fs'),path=require('node:path');
const web=name=>fs.readFileSync(path.resolve(__dirname,name),'utf8');

// Keep the order of the worksheet modules. The allowlist deliberately omits
// macros, cloud adapters, the database engine and all browser entry points.
// Tree shaking drops the unused writers and controls in shared modules.
const shared=new Set(`
core-state office-files compatibility compatibility-version grid split-views split-panes table-references
references function-spellings formula-language r1c1 dependencies numeric blood-model calculation deferred
audit evaluation formula-explanation trace error-checking spill spill-space data names function-inputs formulas workbook selection blocks band-styles
shift-cells special-cells legacy-arrays editing paste-rules panels formatting cell-layout cell-decorations format-fields
format-cells cell-styles excel-styles text-runs excel-text review excel-review conditional conditional-bars
conditional-icons condition-thresholds protection excel-protection outline excel-outline subtotals sort excel-sort
filters excel-filters advanced-filter excel-advanced analysis consolidate saved-prices connected text-files
checkboxes validation pivots pivot-calculations pivot-filters pivot-show pivot-details pivot-pages pivot-groups
pivot-axes pivot-report pivot-layout slicers excel-slicers tables record-sheet cube-expression cube-model
excel-model model-storage model-archive model-reports model-import cube-report what-if scenarios solver-model
excel-what-if workbook-links linked-snapshots link-source phonetic pictures picture-drawings drawing-links
form-controls shapes excel-shapes excel-controls excel-pictures picture-writer sparklines excel-sparks chart-links chart-sheets
chart-types chart-pairs chart-circles chart-view chart-depth chart-surface chart-modern chart-modern-options
chart-bins chart-distributions chart-hierarchy chart-statistics chart-axes chart-options charts excel-operators
excel excel-writer excel-tables excel-pivots excel-pivot-filters excel-pivot-groups excel-rules excel-validation excel-checkboxes
excel-chart-stats excel-chart-ex excel-chart-view excel-charts tabs sheet-group custom-views excel-views storage
db-worker sql-params database transform-data profile-data analysis-data analysis-questions formula-patterns sheet-links agent-table agent-rounding agent-refresh agent-reconcile agent-versions change-references agent-change agent-restore agent-range agent-contract agent-read agent-links agent-dates agent-issues agent-investigation agent-recovery agent-formulas agent-preview agent-repairs agent-column agent-record agent-question agent-plan-checks agent-session
query-language query-calendar query-steps query-split query-requests query-compile
query-advanced query-tables excel-queries power-query-package transform-calendar transform-files query-input-tables
transform-sources query-descriptors sql-forms page-settings excel-pages excel-page-images page-images header-footer print-layout
page-breaks`.trim().split(/\s+/));

function readerParts(scripts){
  for(const name of shared)if(!scripts.includes(name))throw Error('Unknown worksheet module '+name);
  return ['const location=undefined,localStorage=undefined;',
    ...scripts.filter(name=>shared.has(name)).map(name=>web(name+'.js')),web('reader-entry.js')];
}

// The offline worker runs this fixed program. The package supplies its
// decoder and calculation code. Workbook bytes arrive through postMessage.
function workerSource(scripts){
  // Shake the reader at module scope first. Nesting the entire worksheet
  // inside the factory would also retain unreachable editor and UI code.
  const {transformSync,buildSync}=require('esbuild');
  const reader=transformSync([...readerParts(scripts),'export {openWorkbook};'].join('\n'),{
    sourcefile:'reader.js',target:'es2022',treeShaking:true,format:'iife',globalName:'workbook'
  }).code;
  const program=[
    "'use strict';",
    'import {zipSync,unzipSync,zlibSync,unzlibSync,strFromU8,strToU8} from "fflate";',
    'const Codec={zipSync,unzipSync,zlibSync,unzlibSync,strFromU8,strToU8,SSF:require("ssf")};',
    'const {DOMParser:XMLReader,XMLSerializer,DOMImplementation}=require("@xmldom/xmldom");',
    'const document={implementation:new DOMImplementation()};',
    'class DOMParser extends XMLReader{constructor(){super({onError(level){if(level!=="warning")throw Error("Invalid XML.")}})}}',
    web('agent-batch.js'),
    'function createReader(compiled,FUNCTION_INDEX){',
    'const engine=new WebAssembly.Instance(compiled,{env:{kh_sheet_request(){throw Error("Worksheet commands disabled.")}}}).exports;',
    'engine.__wasm_call_ctors();',
    reader,
    'return workbook.openWorkbook;',
    '}',
    'self.onmessage=async({data:{module,index,file,kind,name,grant,now,reference,job,options}})=>{',
    '  let bytes;',
    '  try{bytes=new Uint8Array(await file.arrayBuffer())}catch{self.postMessage(agentBatch.error(options.index,"file"));return}',
    '  const open=()=>createReader(module,structuredClone(index))(bytes,kind,name,grant,now,reference);',
    '  self.postMessage(agentBatch.run(open,job,options));',
    '};'
  ].join('\n');
  const {outputFiles}=buildSync({
    stdin:{contents:program,sourcefile:'batch-reader.js',resolveDir:__dirname},
    write:false,bundle:true,treeShaking:true,format:'iife',platform:'browser',target:'es2022',minify:true
  });
  return outputFiles[0].contents;
}
module.exports={readerParts,workerSource};
