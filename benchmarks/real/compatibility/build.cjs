// Build an offline report from the same verified counts as the XLSX. Keep the
// rendering step pure so layout tests can run without writing release files.
'use strict';
const fs=require('node:fs');
const path=require('node:path');
const assert=require('node:assert/strict');
const project=path.resolve(__dirname,'../..');
const web=path.resolve(project,'../khartoum/web');
const output=path.join(project,'compatibility.html');
const read=(...parts)=>fs.readFileSync(path.join(...parts),'utf8');
const local=file=>read(__dirname,file);
function asset(file,type){
  return 'data:'+type+';base64,'+fs.readFileSync(path.join(web,file)).toString('base64');
}
function render(data){
  const stamp=new Date(data.asOf+'T00:00:00Z');
  assert.equal(stamp.toISOString().slice(0,10),data.asOf);
  for(const key of ['appSha256','wasmSha256'])assert.match(data[key],/^[0-9a-f]{64}$/);
  const fonts=['Anton','OpenMono'].map(name=>{
    const file=name==='Anton'?'anton.woff2':'openmono-regular-latin.woff2';
    // Normalize the line endings and trailing spaces in the inline comment
    // so a checkout with LF line endings can reproduce the report exactly.
    const license=read(web,'fonts',name+'-OFL.txt').trimEnd().replace(/[ \t]*\r?\n/g,'\n');
    assert(!license.includes('*/')&&!/<\/style/i.test(license));
    return '/*\n'+license+'\n*/\n@font-face{font-family:'+name+';src:url("'+
      asset('fonts/'+file,'font/woff2')+'") format("woff2");font-display:swap}';
  });
  const {scanner,workbook}=require('./scanner.cjs');
  const script="'use strict';\nconst reportData="+JSON.stringify(data).replace(/</g,'\\u003c')+';\n'+scanner()+workbook()+local('file-finder.js')+'\n'+local('lookup.js')+'\n'+local('app.js');
  assert(!/<\/script/i.test(script));
  const fields={
    ICON:asset('mark.svg','image/svg+xml'),CSS:[...fonts,local('style.css')].join('\n'),JS:script,
    ISO:data.asOf,DATE:stamp.toLocaleDateString('en-GB',{day:'2-digit',month:'short',year:'numeric',timeZone:'UTC'}).toUpperCase(),
    APP:data.appSha256.slice(0,12),WASM:data.wasmSha256.slice(0,12)
  };
  return local('index.html').replace(/@@([A-Z]+)@@/g,(_,key)=>{
    assert(Object.hasOwn(fields,key),key);
    return fields[key];
  });
}
function build(check){
  const html=render(require('../compatibility-data.cjs').verified());
  if(check)assert(read(output)===html,'Rebuild compatibility.html with npm run compatibility.');
  else fs.writeFileSync(output,html);
  console.log((check?'Verified':'Wrote')+' the offline compatibility report.');
}
if(require.main===module)build(process.argv.includes('--check'));
module.exports={render,build,output};
