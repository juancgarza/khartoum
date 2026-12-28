// One fresh browser context per file. Open the real XLSX through the shipped
// import path. No workbook macros, external connections, or file server.
'use strict';
const {chromium}=require('../../khartoum/web/node_modules/playwright-core');
const {pathToFileURL}=require('node:url');
const {createHash}=require('node:crypto');
const {root,manifest,data,compare,fs,path,write,assert,runtime}=require('./common.cjs');

const app=pathToFileURL(path.resolve(__dirname,'../../khartoum/Khartoum.html')).href;
const viewport={width:1280,height:850};
const named=process.argv[2]||'opened';
const waitMs=30000;
const startItem=Number(process.env.START||0);
const limit=Number(process.env.COUNT||400);
const sample=manifest.items.slice(startItem,startItem+limit);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');

async function run(){
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  const results={timestamp:new Date().toISOString(),sha256:manifest.sha256,wasmSha256:runtime.sha256,
    appSha256:sha(fs.readFileSync(new URL(app))),chromium:browser.version(),viewport,waitMs,cases:{}};
  async function attempt(s){
    const file=fs.readFileSync(path.join(root,'xlsx',s.id+'.xlsx'));
    assert.equal(sha(file),s.sha256);
    const book=s.excluded?null:data(s.id);
    const page=await browser.newPage({offline:true,viewport});
    const requests=[],errors=[];
    page.on('request',req=>{if(/^https?:/i.test(req.url()))requests.push('network')});
    page.on('pageerror',e=>errors.push(e.name));
    let timer;
    try{
      await page.goto(app);
      await page.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
      const deadline=new Promise(resolve=>{timer=setTimeout(()=>resolve({status:'timeout'}),waitMs)});
      const reply=await Promise.race([deadline,page.evaluate(async ({b64,id,cells})=>{
        const bytes=fromBase64(b64);
        let status='parser';
        try{
          await new Promise(r=>requestAnimationFrame(r));
          const start=performance.now();
          const next=fromExcel(bytes,'Case '+id);
          const parse=performance.now()-start;
          status='worksheet';
          loadBook(next);
          const first=document.getElementById('canvas').getBoundingClientRect().width;
          const elapsed=performance.now()-start;
          if(!first||book.name!=='Case '+id||!(model instanceof BloodWorkbook))return {status:'incomplete'};
          const results=cells?.map(([t,r,c])=>{
            const v=model.getCell(t,r,c);
            if(!v)return null;
            if(v.type===1)return Number(v.text);
            if(v.type===4)return v.text==='TRUE';
            if(v.type===16)return {error:v.text};
            return v.text;
          });
          const sourceCount=model.inputs.reduce((sum,m)=>sum+Array.from(m.values()).filter(v=>v.startsWith('=')).length,0);
          const errorCount=model.results.reduce((sum,m)=>sum+Array.from(m.cells.values()).filter(v=>v.type===16).length,0);
          return {status:'opened',parse,elapsed,tabs:book.sheets.length,warnings:book.importWarnings?.length||0,
            sourceCount,errorCount,results};
        }catch(e){
          const reason=String(e?.message||e);
          // Return coarse error classes only. Never copy cell values to receipts.
          const category=/range|size|large|limit|exceed|million/i.test(reason)?'range':
            /unreachable|stack|memory|RuntimeError/i.test(reason)?'runtime':
            /xml|zip|corrupt/i.test(reason)?'format':'other';
          return {status:status+'-'+category};
        }
      },{b64:file.toString('base64'),id:s.id,cells:book?.expected.map(v=>v.slice(0,3))})]);
      if(reply.status==='opened'&&reply.tabs!==s.sheets)reply.status='incomplete';
      if(book&&reply.status==='opened')reply.agreed=compare(reply.results,book.expected.map(v=>v[3]));
      delete reply.results;
      if(errors.length)reply.status='page-error';
      if(requests.length)throw Error('Unexpected network request');
      return reply;
    }finally{
      clearTimeout(timer);
      await page.context().close().catch(()=>{});
    }
  }
  try{
    // A single unreported warm-up uses an eligible small workbook.
    await attempt(manifest.items.find(r=>!r.excluded&&r.formulas<10));
    for(const s of sample){
      const val=await attempt(s);
      results.cases[s.id]=val;
      const n=Object.keys(results.cases).length;
      if(n%25===0||n===sample.length){
        console.log(n,'/',sample.length,'attempted,',Object.values(results.cases).filter(x=>x.status==='opened').length,'opened');
        assert.equal(results.appSha256,sha(fs.readFileSync(new URL(app))),'App changed during test');
        write(named,results);
      }
    }
  }finally{await browser.close()}
}
run().catch(e=>{console.error(e.message.slice(0,210));process.exitCode=1});
