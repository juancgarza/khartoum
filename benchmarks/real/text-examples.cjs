'use strict';
// Microsoft Support's TEXT tutorial includes shared formulas and functions
// like FORMULATEXT. Check every formula, including exact whitespace.
const path=require('node:path');
const {root,download,runExamples,checkCells,verifyCells}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.TEXT_FILES||path.join(root,'benchmarks/.out/text'));
const examples=[['microsoft-text','10a1173997377266c2fbbb8be3bfc5e14e0038248af502af859ecb060ca6db7d',168]];
const url='https://download.microsoft.com/download/6/A/8/6A818B0B-06F4-4E41-80DE-D383A3B89865/TEXT%20function%20examples.xlsx';
if(require.main===module)runExamples({suite:'text',folder,examples,get:()=>download(url),check:checkCells,
  options:{pattern:'.*',clock:Date.UTC(2016,9,27,16,47,25,760)},verify:verifyCells})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
