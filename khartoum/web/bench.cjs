// Same inputs and timings work on both the original standalone HTML and new builds.
const { chromium } = require('playwright-core');
const { pathToFileURL } = require('node:url');
const path = require('node:path');
const assert = require('node:assert/strict');
(async () => {
  const browser = await chromium.launch({executablePath: process.env.CHROME});
  try {
    for (const rows of (process.env.ROWS || '100,1000,10000').split(',').map(Number)) {
      const page = await browser.newPage({viewport:{width:1280,height:850}});
      page.on('pageerror', e => console.error(e.message));
      await page.goto(pathToFileURL(path.resolve(process.argv[2] || path.join(__dirname,'../Khartoum.html'))).href);
      const result = await page.evaluate(async n => {
        // Small repeating numeric inputs, one per-row formula, and a total.
        const data = Array.from({length:n}, (_,i) => [String(i+1),'2','3','4','5','6','7','8','9','=A'+(i+1)+'*B'+(i+1)]);
        data[0][10] = '=SUM(J1:J'+n+')';
        const now = () => performance.now();
        const flush = () => document.getElementById('canvas').getBoundingClientRect();
        let start = now();
        loadBook({name:'Benchmark',index:0,sheets:[sheet('Transactions',data)]});
        flush();
        const loadMs=Math.round(now()-start);
        const cells=document.querySelectorAll('#grid td').length;
        const edits=[];
        for (let i=0;i<5;i++){
          start=now(); (typeof writeCells==="function"?writeCells:change)(()=>set(0,0,String(i+2))); flush(); edits.push(now()-start);
          await new Promise(resolve=>requestAnimationFrame(resolve));
        }
        return {rows:n,loadMs,medianEditMs:+edits.sort((a,b)=>a-b)[2].toFixed(1),cells,total: values[0][10]};
      },rows);
      console.log(JSON.stringify(result));
      assert.equal(+result.total,rows*(rows+1)+10);
      await page.close();
    }
  }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1})
