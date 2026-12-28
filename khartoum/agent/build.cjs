'use strict';
// Assemble the same workbook reader and evaluator as the worksheet. Import
// only trusted source files at build time. The resulting binary needs no
// compiler, dynamic code loading, browser, HTTP server or installed packages.
const {readFileSync:read,writeFileSync:write,mkdirSync,readdirSync}=require('node:fs');
const {resolve}=require('node:path');
const {buildSync,transformSync}=require('esbuild');
const pack=require('../web/pack.cjs');
const here=file=>resolve(__dirname,file);
const web=file=>read(here('../web/'+file),'utf8');

const {readerParts}=require('../web/reader-build.cjs');
function prepare({entry,wasm,output=here('dist/workbook.cjs')}={}){
  mkdirSync(here('dist'),{recursive:true});
  const parts=readerParts(pack.scripts);
  parts.push(entry||'export {openWorkbook,WorkbookToolError,validateRecipe};');
  const program=transformSync(parts.join('\n'),{
    sourcefile:'workbook.js',target:'node20',treeShaking:true,format:'iife',globalName:'workbook'
  }).code;
  // A factory gives each open workbook a private Blood memory and state.
  // No worksheet text is ever substituted into this program.
  const blob=wasm?Buffer.from(wasm).toString('base64'):pack.engines().sheet;
  const source=[
    "'use strict';",
    "const Codec={...require('fflate'),SSF:require('ssf')};",
    "const {DOMParser:XMLReader,XMLSerializer,DOMImplementation}=require('@xmldom/xmldom');",
    "const document={implementation:new DOMImplementation()};",
    "class DOMParser extends XMLReader{constructor(){super({onError(level){if(level!=='warning')throw Error('Invalid XML.')}})}}",
    "const FUNCTION_INDEX="+web('function-data.json')+";",
    "const compiled=new WebAssembly.Module(Buffer.from('"+blob+"','base64'));",
    "module.exports=function createReader(){",
    "const engine=new WebAssembly.Instance(compiled,{env:{kh_sheet_request(){throw Error('Worksheet commands disabled.')}}}).exports;",
    "engine.__wasm_call_ctors();",program,"return workbook;","};"
  ].join('\n');
  write(output,source);
}
function bundle(){
  const result=buildSync({
    absWorkingDir:__dirname,entryPoints:[here('cli.cjs')],outfile:here('dist/khartoum.cjs'),
    platform:'node',format:'cjs',bundle:true,target:'node20',metafile:true,
    banner:{js:'#!/usr/bin/env node'},legalComments:'eof'
  });
  thirdPartyNotices(result.metafile);
  return result.metafile;
}
// Keep every license and notice shipped with a bundled runtime dependency.
// Build and test dependencies do not enter the standalone program.
function thirdPartyNotices(meta){
  const included=new Set();
  for(const id of Object.keys(meta.outputs['dist/khartoum.cjs'].inputs)){
    if(!id.includes('node_modules/'))continue;
    const match=id.match(/^(.*node_modules\/(?:@[^/]+\/)?[^/]+)\//);
    if(!match||match[1].startsWith('..'))throw Error('Unexpected dependency location '+id);
    included.add(match[1]);
  }
  const notices=['Khartoum Agent third-party notices\n'];
  for(const dir of [...included].sort()){
    const {name,version}=JSON.parse(read(here(dir+'/package.json'),'utf8'));
    const files=readdirSync(here(dir)).filter(f=>/^(?:licen[sc]e|copying|notice)(?:\..+)?$/i.test(f)).sort();
    if(!files.length)throw Error('Missing license for '+name);
    notices.push(name+' '+version,'https://www.npmjs.com/package/'+name+'/v/'+version);
    for(const file of files)notices.push(read(here(dir+'/'+file),'utf8').trim()+'\n');
  }
  write(here('dist/Third-party notices.txt'),notices.join('\n'));
}
module.exports={prepare,bundle};
if(require.main===module){prepare();bundle()}
