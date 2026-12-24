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
const notices=['ssf','frac','fflate','ironcalc-mit'].map(name=>
  name+'\n'+fs.readFileSync(path.join(__dirname,licenses,name+'.txt'),'utf8')
).join('\n');
fs.writeFileSync(path.join(__dirname,'codecs.js'),bundled.outputFiles[0].text+
  '\n/*'+notices.replaceAll('*/','* /').replace(/<\/script/gi,'<\\/script')+'*/');
