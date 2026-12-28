// Bring the worksheet's name and structured reference scanners into the
// report. A paste is input text only. No evaluator is loaded.
'use strict';
const fs=require('node:fs');
const path=require('node:path');
const web=path.resolve(__dirname,'../../../khartoum/web');

// Also recognize bindings and callback arguments in saved XLSX syntax.
// Build the alias table once for all the formulas in a file.
const bindingNames=['LET','LAMBDA','MAP','REDUCE','SCAN','MAKEARRAY','BYCOL','BYROW',
  'HSTACK','VSTACK','GROUPBY','PIVOTBY'];
function calls(input,index){
  const names=new Set();
  // A semicolon can delimit arguments. Literal contents are ignored by
  // formulaWords, so normalizing it does not change a recognized name.
  for(const word of formulaWords(input.replaceAll(';',','),aliases,true)){
    if(word.local)continue;
    const key=word.name.replace(/^_XLFN\./,'').replace(/^_XLWS\./,'');
    if(word.call||(word.reduce||word.callback)&&index.has(key))names.add(key);
  }
  return [...names];
}

function scanner(){
  const {transformSync}=require(path.join(web,'node_modules/esbuild'));
  const parts=['table-references','references'].map(file=>fs.readFileSync(path.join(web,file+'.js'),'utf8'));
  parts.push('const aliases=new Map('+JSON.stringify(bindingNames.map(name=>['_XLFN.'+name,name]))+');',
    'export {inputText}; export '+calls.toString());
  return transformSync(parts.join('\n'),{
    sourcefile:'function-names.js',format:'iife',globalName:'worksheetScan',treeShaking:true,target:'es2022'
  }).code;
}
function workbook(){
  const {buildSync}=require(path.join(web,'node_modules/esbuild'));
  const read=file=>fs.readFileSync(file,'utf8');
  const license=read(path.join(web,'node_modules/fflate/LICENSE')).trim();
  const contents=[
    "import {unzipSync,strFromU8} from 'fflate';const Codec={strFromU8};",
    read(path.join(web,'excel.js')),read(path.join(__dirname,'workbook.js'))
  ].join('\n');
  const build=buildSync({
    absWorkingDir:web,stdin:{contents,resolveDir:web,sourcefile:'workbook.js'},write:false,bundle:true,
    format:'iife',globalName:'worksheetFiles',treeShaking:true,target:'es2022'
  });
  return '/* fflate\n'+license+'\n*/\n'+build.outputFiles[0].text;
}
module.exports={scanner,workbook};
