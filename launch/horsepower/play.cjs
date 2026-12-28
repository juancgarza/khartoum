// Package an offline, editable Khartoum spreadsheet with a filmed pose strip.
// No hosting, CDN or Python needed. The monitor reads the local Wasm model.
'use strict';
const assert=require('node:assert/strict');
const path=require('node:path'),fs=require('node:fs');
const {pathToFileURL}=require('node:url');
const {execFileSync}=require('node:child_process');
const {chromium}=require('../../khartoum/web/node_modules/playwright-core');
const root=path.join(__dirname,'../.cache/bloodshot');
const out=path.join(__dirname,'../output/Horsepower');
const test=process.argv.includes('--layout');
const file=test?path.join(root,'layout.html'):path.join(out,'One-Horsepower.html');
const data=fs.readFileSync(path.join(root,'gallop.tsv'),'utf8').trim().split('\n').map(r=>r.split('\t').map(Number));
const clocks=data.slice(174,240).map(row=>row.slice(2,6));
const screens=path.join(root,'screens');
fs.mkdirSync(screens,{recursive:true});
function sprite(f){
  const dst=path.join(root,'poses','f'+f+'.webp'),src=path.join(root,'poses','f'+f+'.png');
  if(!fs.existsSync(dst)||fs.statSync(dst).mtimeMs<fs.statSync(src).mtimeMs){
    execFileSync('ffmpeg',['-v','error','-nostdin','-y','-i',src,'-c:v','libwebp','-q:v','84','-compression_level','5',dst]);
  }
  return 'data:image/webp;base64,'+fs.readFileSync(dst).toString('base64');
}
const all=Array.from({length:66},(_,i)=>sprite(test?174:174+i));
const html=fs.readFileSync(path.join(root,'portable.html'),'utf8');
const monitor=fs.readFileSync(path.join(__dirname,'monitor.html'),'utf8')
  .replace('/*POSES*/[]',JSON.stringify(all)).replace('/*CLOCKS*/[]',JSON.stringify(clocks));
assert(html.trim().endsWith('</html>'));
fs.writeFileSync(file,html.slice(0,html.lastIndexOf('</html>'))+monitor+'\n</html>\n');
console.log('Wrote',path.basename(file),fs.statSync(file).size,'bytes.');
async function run(){
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  try{
    const page=await browser.newPage({viewport:{width:1440,height:810},deviceScaleFactor:2,offline:true,reducedMotion:'reduce'});
    const errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    await page.goto(pathToFileURL(file).href);
    await page.waitForFunction(()=>window.khartoumReady&&!document.getElementById('hp-monitor').hidden);
    await page.evaluate(()=>{select(1,1);return document.fonts.ready});
    await page.waitForFunction(()=>document.querySelector('#hp-rate b').textContent==='2'&&document.getElementById('toast').hidden);
    const rect=await page.locator('#hp-canvas').boundingBox();
    const m=await page.locator('#hp-monitor').boundingBox();
    const keys=await page.evaluate(()=>Array.from(document.querySelectorAll('#grid tr')).slice(0,9).map(row=>Array.from(row.cells).slice(0,7).map(td=>{
      const r=td.getBoundingClientRect();return [r.left,r.top,r.width,r.height]
    })));
    console.log('Monitor',rect,'\nRows',keys.slice(0,2).map(line=>line.slice(0,3)));
    const shot=name=>page.screenshot({path:path.join(root,name+'.png')});
    assert.deepEqual([rect.x,rect.y,rect.width,rect.height],[899,253.5,518,291.375]);
    assert.deepEqual([m.x,m.y,m.width,Math.ceil(m.height)],[898,202.5,520,467]);
    const seek=async n=>{
      await page.locator('#hp-seek').evaluate((input,n)=>{
        input.value=n;input.dispatchEvent(new Event('input',{bubbles:true}));
      },n);
      await page.waitForFunction(n=>document.querySelector('#hp-time').textContent==='F '+String(n).padStart(4,'0'),n);
    };
    await seek(174);
    await shot('desktop-live');
    await shot('desktop');
    fs.writeFileSync(path.join(root,'desktop.json'),JSON.stringify({rect,m,keys},null,2));
    // Real monitor plates. Freeze time with the seek control and cache the
    // uncompressed original on the canvas to avoid a WebP generation.
    for(let n=174;n<(test?175:234);n++){
      await seek(n);
      const png='data:image/png;base64,'+fs.readFileSync(path.join(root,'poses','f'+n+'.png')).toString('base64');
      const values=await page.evaluate(async url=>{
        const im=new Image();im.src=url;await im.decode();
        const surface=document.querySelector('#hp-canvas');
        surface.getContext('2d').drawImage(im,0,0,surface.width,surface.height);
        document.querySelector('#hp-toggle').textContent='Pause';
        return Array.from(document.querySelectorAll('#hp-feet b'),e=>Number(e.textContent));
      },png);
      values.forEach((val,j)=>assert(Math.abs(val-data[n][j+2])<=0.000501,'Readout drift at f'+n));
      await page.screenshot({path:path.join(screens,'f'+n+'.png'),clip:{x:898,y:202,width:520,height:468}});
    }
    console.log('Captured the live monitor and checked all four phase readouts.');
    // The racing tunnel uses unmodified cells from the actual workbook.
    const b=keys[0][0],e=keys[0][6],start=keys[6][0],height=keys[7][0][1]-keys[6][0][1];
    console.log('Cell bounds',b,e,start,height);
    const clip={x:b[0],y:b[1],width:e[0]+e[2]-b[0],height:keys[8][0][1]-b[1]+Math.floor((810-keys[8][0][1]-54)/keys[8][0][3])*keys[8][0][3]};
    assert(clip.width>750&&clip.x+clip.width<m.x);
    await page.screenshot({path:path.join(root,'table.png'),clip});
    const clip2={x:keys[6][1][0],y:start[1],width:e[0]+e[2]-keys[6][1][0],height:height+12*keys[7][0][3]};
    await page.screenshot({path:path.join(root,'numbers.png'),clip:clip2});
    await page.evaluate(()=>{writeCells(()=>set(1,1,'8'));select(1,1)});
    await page.waitForFunction(()=>document.querySelector('#hp-rate b').textContent==='8');
    await page.screenshot({path:path.join(root,'door.png'),clip:{x:0,y:119,width:490,height:275}});
    await page.evaluate(()=>{writeCells(()=>set(1,1,'2'));select(1,1)});
    await page.waitForFunction(()=>document.querySelector('#hp-rate b').textContent==='2');
    for(const width of [320,390,768,1024,1440]){
      await page.setViewportSize({width,height:width===1440?810:844});
      const ok=await page.locator('#hp-monitor').evaluate(el=>{
        const rect=el.getBoundingClientRect();
        return rect.x>=0 && rect.right<=innerWidth && rect.top>=0 && rect.bottom<=innerHeight &&
          el.scrollWidth<=el.clientWidth+1 && el.querySelector('#hp-toggle').getBoundingClientRect().right<=rect.right;
      });
      assert.ok(ok,'Monitor overflow at '+width);
      if(width===390)await shot('phone');
    }
    if(!test){
      const proof=()=>page.evaluate(()=>({
        cell:Number(model.getCell(0,2,2).text),text:document.querySelector('#hp-rate b').textContent,
        px:document.querySelector('#hp-canvas').toDataURL('image/webp',.5).slice(0,3000),
        phase:Number(document.querySelector('#hp-feet b').textContent),
        row:Number(document.querySelector('#hp-seek').value)+7,
        phases:Array.from(document.querySelectorAll('#hp-feet b'),(b,i)=>
          Math.abs(Number(b.textContent)-Number(model.getCell(0,Number(document.querySelector('#hp-seek').value)+7,i+3).text)))
      }));
      // Precise seeking, including the end of the 1,080-frame workbook.
      await seek(1079);
      assert.equal((await proof()).row,1086);
      await page.locator('#hp-seek').press('ArrowLeft');
      await page.waitForFunction(()=>document.querySelector('#hp-time').textContent==='F 1078');
      await seek(12);
      assert.equal((await proof()).row,19);
      for(const n of [8,0,-1,2]){
        await page.locator('[data-hp="'+n+'"]').click();
        await page.waitForFunction(n=>document.querySelector('#hp-rate b').textContent===String(n),n);
        const a=await proof();
        await page.waitForFunction(row=>Number(document.querySelector('#hp-seek').value)+7>=row+5,a.row);
        const b=await proof();
        assert.equal(b.cell,n);
        assert(a.phases.concat(b.phases).every(v=>v<=.000501));
        assert.equal(b.text,String(n));
        if(n===0){assert.equal(b.px,a.px);assert.equal(a.phase,b.phase)}
        else {
          assert.ok(a.px!==b.px,'Image should change at '+n+' m/s');
          const progress=n<0?a.phase-b.phase:b.phase-a.phase;
          const expected=Math.abs(n)*(b.row-a.row)/(30*4.4);
          assert.ok(Math.abs((progress+1)%1-expected%1)<.0011,'Wrong phase increment at '+n);
        }
      }
      await page.locator('#hp-toggle').click();
      const paused=await proof();await page.waitForTimeout(140);
      assert.deepEqual(await proof(),paused);
      await page.locator('#hp-close').click();
      assert(await page.locator('#hp-open').isVisible());
      await page.locator('#hp-open').click();
      await page.evaluate(()=>{select(1,1);focusGrid()});
      await page.keyboard.type('8');
      await page.keyboard.press('Enter');
      await page.waitForFunction(()=>document.querySelector('#hp-rate b').textContent==='8');
      console.log('Verified seek and single-step, four speeds, phase alignment, pause, minimize, restore and a typed B2 edit.');
    }
    assert.deepEqual(errors,[]);
  }finally{await browser.close()}
}
run().catch(e=>{console.error(e);process.exitCode=1});
