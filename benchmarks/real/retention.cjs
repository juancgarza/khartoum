// Untimed, separate from the published import and API timings. Export each
// original workbook to a memory buffer, read that buffer back, then change
// only the cached answers in another copy of each comparable workbook.
'use strict';
const {chromium}=require('../../khartoum/web/node_modules/playwright-core');
const {pathToFileURL}=require('node:url');
const {createHash}=require('node:crypto');
const {root,manifest,read,write,fs,path,runtime,assert}=require('./common.cjs');
const app=path.resolve(__dirname,'../../khartoum/Khartoum.html');
const sha=b=>createHash('sha256').update(b).digest('hex');
// A fresh compatibility run follows the separately recorded current import.
const current=process.argv.includes('--current');
const opened=read(current?'latest-opened':'opened');
assert.equal(opened.wasmSha256,runtime.sha256);
assert.equal(opened.appSha256,sha(fs.readFileSync(app)));
assert.equal(opened.sha256,manifest.sha256);

function probe({base64,check,current}){
  const src=fromBase64(base64);
  const start=(payload,name)=>{
    loadBook(fromExcel(payload,name));
    if(book.name!==name||!(model instanceof BloodWorkbook))throw Error('Incomplete import');
  };
  const equations=()=>{
    const cells=new Map();
    for(const [i,tab] of model.inputs.entries())for(const [id,text] of tab){
      if(text.startsWith('='))cells.set(i*tabStride+id,text);
    }
    return cells;
  };
  const answers=keys=>Array.from(keys,id=>{
    const index=Math.floor(id/tabStride);
    const v=model.results[index]?.cells.get(id%tabStride);
    return v?[v.type,v.text]:null;
  });
  const preserved=(a,b)=>a.reduce((n,x,i)=>n+Number(x&&b[i]&&x[0]===b[i][0]&&x[1]===b[i][1]),0);
  const r={stage:'open'};
  try{
    start(src,'Original');
    const sheets=book.sheets.map(s=>s.name);
    const expected=equations(),keys=Array.from(expected.keys());
    r.source=expected.size;
    const values=check?answers(keys):null;
    const members=new Set(model.iterationReport?.members||[]);
    if(current&&check){
      r.iterationCells=keys.filter(id=>members.has(id)).length;
      r.pendingCells=keys.filter(id=>model.pendingCalculation?.has(id)).length;
    }
    r.stage='export';
    const encoded=excelBytes();
    r.stage='reopen';
    start(encoded,'Reopened');
    r.tabs=JSON.stringify(sheets)===JSON.stringify(book.sheets.map(s=>s.name));
    const reread=equations();
    r.total=reread.size;
    r.present=keys.filter(k=>reread.has(k)).length;
    r.text=keys.filter(k=>reread.get(k)===expected.get(k)).length;
    if(check){
      r.stable=preserved(values,answers(keys));
      r.stage='control';
      const parts=unpackWorkbook(src);
      const marker='KH_TEST_ONLY_55a41ffcd5';
      if(values.some(v=>v&&v[1]===marker))throw Error('Invalid marker');
      let changed=0;
      for(const part of Object.keys(parts)){
        if(!/^xl\/worksheets\/[^/]+\.xml$/.test(part))continue;
        const xml=xmlPart(parts,part);
        for(const c of descendants(firstTag(xml,'sheetData'),'c')){
          if(!child(c,'f'))continue;
          c.setAttribute('t','str');
          const value=child(c,'v')||xmlChild(c,'v');
          value.textContent=marker;
          changed++;
        }
        savePart(parts,part,xml);
      }
      r.altered=changed;
      start(Codec.zipSync(parts,{level:1}),'Control');
      const output=answers(keys);
      r.recomputed=preserved(values,output);
      if(current){
        r.markerResults=output.filter(v=>v&&v[1]===marker).length;
        r.iterationChanges=keys.filter((id,j)=>members.has(id)&&!preserved([values[j]],[output[j]])).length;
      }
      r.controlFormulas=equations().size;
    }
    r.stage='complete';
  }catch{/* Only the stage crosses the isolation boundary on failure. */}
  return r;
}

async function run(){
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  assert.equal(browser.version(),opened.chromium);
  const receipt={timestamp:new Date().toISOString(),sha256:manifest.sha256,chromium:browser.version(),
    appSha256:opened.appSha256,wasmSha256:runtime.sha256,cases:{}};
  const count=Number(process.env.COUNT||400),prefix=(current?'latest-':'')+(count===400?'retention':'retention-test');
  try{
    for(const [i,c] of manifest.items.slice(0,count).entries()){
      const buf=fs.readFileSync(path.join(root,'xlsx',c.id+'.xlsx'));
      assert.equal(sha(buf),c.sha256);
      const page=await browser.newPage({viewport:opened.viewport,offline:true});
      const errors=[];
      let network=false,handle;
      page.on('request',r=>{if(/^https?:/i.test(r.url()))network=true});
      page.on('pageerror',()=>errors.push('error'));
      try{
        await page.goto(pathToFileURL(app).href);
        await page.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
        const timeout=new Promise(resolve=>{handle=setTimeout(()=>resolve({stage:'timeout'}),60000)});
        const r=await Promise.race([page.evaluate(probe,{base64:buf.toString('base64'),current,check:current?c.formulas>0:!c.excluded}),timeout]);
        if(errors.length)r.stage='page-error';
        assert(!network);
        receipt.cases[c.id]=r;
      }finally{
        clearTimeout(handle);
        await page.context().close().catch(()=>{});
      }
      if((i+1)%25===0||i+1===count){
        assert.equal(opened.appSha256,sha(fs.readFileSync(app)),'App changed during test');
        write(prefix,receipt);
        const a=Object.values(receipt.cases);
        console.log(i+1,'checked,',a.filter(r=>r.stage==='complete').length,'complete,',
          a.filter(r=>r.tabs&&r.total===r.source&&r.present===r.source).length,'retain positions,',
          a.filter(r=>r.recomputed!==undefined&&r.recomputed!==r.source).length,'cache differences');
      }
    }
  }finally{await browser.close()}
}
run().catch(e=>{console.error(e.message.slice(0,170));process.exitCode=1});
