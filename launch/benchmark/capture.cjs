// Capture only the built-in example in fresh offline pages. No forum data.
const {chromium}=require('../../khartoum/web/node_modules/playwright-core');
const {pathToFileURL}=require('node:url');
const {mkdirSync,writeFileSync}=require('node:fs');
const {resolve}=require('node:path');
const {createHash}=require('node:crypto');
const assert=require('node:assert/strict');
const {engines}=require('../../khartoum/web/pack.cjs');
const browserBench=require('../../benchmarks/results/browser.json');
const verified=require('../../benchmarks/results/verified.json');
const root=resolve(__dirname,'../.cache/benchmark/frames');
mkdirSync(root,{recursive:true});

(async()=>{
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  try{
    const viewport=browserBench.viewport,deviceScaleFactor=2;
    const page=await browser.newPage({viewport,deviceScaleFactor,offline:true});
    const errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    await page.goto(pathToFileURL(resolve(__dirname,'../../khartoum/Khartoum.html')).href);
    const wasm=engines().sheet;
    assert.equal(createHash('sha256').update(Buffer.from(wasm,'base64')).digest('hex'),browserBench.wasmSha256);
    const functions=await page.evaluate(async wasm=>{
      await document.fonts.ready;
      if(!(model instanceof BloodWorkbook)||!document.documentElement.innerHTML.includes(wasm))throw Error('Incorrect runtime');
      return Array.from(bloodFunctions).sort();
    },wasm);
    assert.equal(verified.engines.khartoum.version,browserBench.wasmSha256);
    const frames={viewport,deviceScaleFactor,functions,wasmSha256:browserBench.wasmSha256};
    await page.waitForFunction(()=>document.getElementById('toast').hidden);
    await page.evaluate(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve()))));
    await page.screenshot({path:resolve(root,'stable.png'),animations:'disabled'});
    // Use a responsive layout for the portrait cut, in a fresh private context.
    const phone=await browser.newPage({viewport:{width:436,height:781},deviceScaleFactor:3,offline:true});
    phone.on('pageerror',e=>errors.push(e.message));
    await phone.goto(pathToFileURL(resolve(__dirname,'../../khartoum/Khartoum.html')).href);
    await phone.evaluate(()=>document.fonts.ready);
    await phone.waitForFunction(()=>document.getElementById('toast').hidden);
    await phone.screenshot({path:resolve(root,'phone.png'),animations:'disabled'});
    assert.deepEqual(errors,[]);
    assert.equal(functions.length,492);
    writeFileSync(resolve(root,'capture.json'),JSON.stringify(frames,null,2));
    console.log('Captured both layouts with',functions.length,'function names on the benchmarked Wasm.');
  }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
