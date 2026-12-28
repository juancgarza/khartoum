// Record 60 real mobile frames from the self-contained workbook. A clean
// profile and offline browser make a network dependency a test failure.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs'),path = require('node:path');
const {pathToFileURL} = require('node:url');
const {chromium} = require('../../khartoum/web/node_modules/playwright-core');
const root=path.join(__dirname,'../.cache/bloodshot');
const dry=process.argv.includes('--layout');
const file=dry?path.join(root,'layout.html'):path.join(__dirname,'../output/Horsepower/One-Horsepower.html');
const target=path.join(root,'phone');
fs.mkdirSync(target,{recursive:true});
async function shoot(){
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  try{
    const page=await browser.newPage({viewport:{width:405,height:720},deviceScaleFactor:8/3,
      offline:true,reducedMotion:'reduce',hasTouch:true});
    const errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    await page.goto(pathToFileURL(file).href);
    await page.waitForFunction(()=>window.khartoumReady&&!document.getElementById('hp-monitor').hidden&&document.getElementById('toast').hidden);
    await page.evaluate(()=>{select(1,1);return document.fonts.ready});
    const rect=await page.locator('#hp-canvas').boundingBox();
    console.log('Mobile aperture at',rect);
    assert.equal(rect.width,368);
    for(let n=174;n<(dry?175:234);n++){
      const targetFile=path.join(target,'f'+n+'.png');
      if(!dry&&process.argv.includes('--resume')&&fs.existsSync(targetFile)&&
         fs.statSync(targetFile).mtimeMs>fs.statSync(file).mtimeMs&&
         fs.readFileSync(targetFile).subarray(-8,-4).toString()==='IEND')continue;
      await page.locator('#hp-seek').evaluate((input,n)=>{
        input.value=n;input.dispatchEvent(new Event('input',{bubbles:true}));
      },n);
      await page.waitForFunction(n=>document.querySelector('#hp-time').textContent==='F '+String(n).padStart(4,'0'),n);
      const png='data:image/png;base64,'+fs.readFileSync(path.join(root,'poses','f'+n+'.png')).toString('base64');
      const phase=await page.evaluate(async url=>{
        const image=new Image();image.src=url;await image.decode();
        document.querySelector('#hp-canvas').getContext('2d').drawImage(image,0,0);
        document.querySelector('#hp-toggle').textContent='Pause';
        return Number(document.querySelector('#hp-feet b').textContent);
      },png);
      const shot=await page.screenshot({path:targetFile});
      assert.equal(shot.readUInt32BE(16),1080);assert.equal(shot.readUInt32BE(20),1920);
      assert.ok(phase>=0 && phase<=1);
    }
    assert.deepEqual(errors,[]);
    console.log('Vertical worksheet footage ready.');
  }finally{await browser.close()}
}
shoot().catch(e=>{console.error(e);process.exitCode=1});
