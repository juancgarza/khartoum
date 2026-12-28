// Only workbook codecs and number formatting ship with the UI. The formula
// reference metadata has its own MIT notice, independent of the test oracle.
const fs=require('node:fs'),path=require('node:path');
const bundled=require('esbuild').buildSync({
  stdin:{
    contents:'export {zipSync,unzipSync,zlibSync,unzlibSync,strFromU8,strToU8} from "fflate"; export {default as SSF} from "ssf"',
    resolveDir:__dirname
  },
  bundle:true,write:false,format:'iife',globalName:'Codec',minify:true
});
const licenses=fs.existsSync(path.join(__dirname,'licenses'))?'licenses':'../../licenses';
// Keep the binary and OpenDocument reader compressed and out of the main
// runtime. A short-lived worker loads it only when a local conversion needs it.
const {deflateSync}=require('node:zlib');
// Adapt the pinned ESM source at build time, leaving node_modules intact.
// PtgMemErr and PtgMemNoMem have the same fixed header size as PtgMemArea.
// A no-op skip to the end of the stream would discard the reference tokens
// that follow it, turning a live intersection into a cached #NULL! value.
// See MS-XLS §2.5.198.71/73 and MS-XLSB §2.5.97.55/57.
const dir=path.dirname(require.resolve('xlsx'));
let source=fs.readFileSync(path.join(dir,'xlsx.mjs'),'utf8');
for(const type of ['PtgMemErr','PtgMemNoMem']){
  const before='var parse_'+type+' = parsenoop;';
  if(source.split(before).length!==2)throw Error('Review the SheetJS '+type+' reader before changing versions.');
  source=source.replace(before,'var parse_'+type+' = parse_PtgMemArea;');
}
const at=source.indexOf('export const version = XLSX.version;');
if(at<0)throw Error('Review the SheetJS module exports.');
const modified='SheetJS CE 0.20.3, modified for Khartoum: read PtgMemErr and PtgMemNoMem headers without discarding the expression. File reader only.';
const engine=require('esbuild').buildSync({
  stdin:{contents:source.slice(0,at)+'\nimport * as cp from "./dist/cpexcel.full.mjs"; set_cptable(cp); export {readSync as read};',
    resolveDir:dir,sourcefile:'khartoum-file-reader.mjs'},
  banner:{js:'/*! '+modified+' */'},globalName:'XLSX',bundle:true,write:false,format:'iife',minify:true,charset:'utf8'
}).outputFiles[0].contents;
const legacy=deflateSync(engine,{level:9}).toString('base64');
const notices=['xmldom','ssf','frac','fflate','sheetjs-apache','ironcalc-mit'].map(name=>
  name+'\n'+fs.readFileSync(path.join(__dirname,licenses,name+'.txt'),'utf8')
).join('\n');
fs.writeFileSync(path.join(__dirname,'codecs.js'),bundled.outputFiles[0].text+
  '\nconst officeDecoderData="'+legacy+'";'+
  '\n/*'+modified+'\n'+notices.replaceAll('*/','* /').replace(/<\/script/gi,'<\\/script')+'*/');
