// Browser-only latency, measured separately from the engine comparison.
// Include updating the worksheet and forcing layout. Exclude the next paint.
const {chromium}=require('playwright-core');
const {pathToFileURL}=require('node:url');
const path=require('node:path');
const assert=require('node:assert/strict');
const {createHash}=require('node:crypto');
const {engines}=require('./pack.cjs');
function summarize(samples){
  const a=[...samples].sort((x,y)=>x-y);
  const n=a.length;
  return {n,median:(a[Math.floor((n-1)/2)]+a[Math.floor(n/2)])/2,p95:a[Math.ceil(n*.95)-1]};
}

(async()=>{
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  const viewport={width:1280,height:850};
  const repeats=Number(process.env.REPEATS||7);
  const results={
    measuredAt:new Date().toISOString(),chromium:browser.version(),viewport,unit:'ms',
    wasmSha256:createHash('sha256').update(Buffer.from(engines().sheet,'base64')).digest('hex'),
    warmups:1,repeats,results:[]
  };
  assert(Number.isSafeInteger(repeats)&&repeats>0);
  try{
    for(const rows of (process.env.ROWS||'100,1000,10000').split(',').map(Number)){
      assert(Number.isSafeInteger(rows)&&rows>1&&rows<=20000);
      const page=await browser.newPage({viewport}),errors=[];
      try{
        page.on('pageerror',e=>errors.push(e.message));
        await page.goto(pathToFileURL(path.resolve(__dirname,'../Khartoum.html')).href);
        assert(await page.evaluate(wasm=>typeof BloodWorkbook==='function'&&model instanceof BloodWorkbook&&
          typeof engine.calculate_workbook==='function'&&document.documentElement.innerHTML.includes(wasm),engines().sheet));
        const result=await page.evaluate(async({n,repeats})=>{
          const frame=()=>new Promise(resolve=>requestAnimationFrame(resolve));
          const flush=()=>document.getElementById('canvas').getBoundingClientRect();
          const samples={load:[],edit:[],spill:[]};
          let total,cells;
          function verify(actual,expected){
            if(+actual!==expected)throw Error('Expected '+expected+', got '+actual);
          }
          await document.fonts.ready;
          for(let trial=-1;trial<repeats;trial++){
            const data=Array.from({length:n},(_,i)=>
              [String(i+1),'2','3','4','5','6','7','8','9','=A'+(i+1)+'*B'+(i+1)]);
            data[0][10]='=SUM(J1:J'+n+')';
            const workbook={name:'Benchmark',index:0,sheets:[sheet('Transactions',data)]};
            await frame();
            let start=performance.now();
            loadBook(workbook);flush();total=valueAt(10,0);
            const load=performance.now()-start;
            verify(total,n*(n+1));verify(valueAt(9,n-1),2*n);
            cells=document.querySelectorAll('#grid td').length;
            if(trial>=0)samples.load.push(load);
            for(let i=0;i<7;i++){
              await frame();
              start=performance.now();
              writeCells(()=>set(0,0,String(i+2)));flush();total=valueAt(10,0);
              const latency=performance.now()-start;
              verify(total,n*(n+1)+2*(i+1));
              if(trial>=0)samples.edit.push(latency);
            }
            const spill={name:'Spill',index:0,sheets:[sheet('Series',[['=SEQUENCE('+n+',2)']])]};
            await frame();
            start=performance.now();
            loadBook(spill);flush();
            const last=valueAt(1,n-1),elapsed=performance.now()-start;
            verify(last,n*2);
            if(trial>=0)samples.spill.push(elapsed);
          }
          return {rows:n,filled:n*10+1,domCells:cells,finalTotal:+total,samples};
        },{n:rows,repeats});
        assert.deepEqual(errors,[]);
        result.summary=Object.fromEntries(Object.entries(result.samples).map(([k,v])=>[k,summarize(v)]));
        results.results.push(result);
        console.error(rows+' rows',Object.values(result.summary).map(x=>x.median.toFixed(2)).join(' '));
      }finally{await page.close()}
    }
  }finally{await browser.close()}
  console.log(JSON.stringify(results,null,2));
})().catch(e=>{console.error(e);process.exitCode=1});
