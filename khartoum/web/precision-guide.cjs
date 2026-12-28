'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url');
const guideFile=require('./guide-file.cjs');
require('./harness.cjs')('Penny · compare workbook precision offline, apply once and undo',
async({p,run,assert,press,file})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-precision-')),outbound=[];
  try{
    p.on('request',r=>{if(/^https?:/i.test(r.url()))outbound.push(r.url())});
    const guide=guideFile(file,folder,'precision'),panel=p.locator('dialog.calculation-panel[open]');
    await p.goto(pathToFileURL(guide).href);
    await panel.locator('.precision-summary strong').waitFor();
    const values=()=>run(()=>['E9','D5','I5','I12'].map(addr=>{
      const [x,y]=position(addr),v=model.getCell(0,y+1,x+1);
      return v.type===1?+Number(v.text).toPrecision(15):v.text;
    }));
    const first=[.825,2.48,.01,'REVIEW'];
    assert.deepEqual(await values(),first);
    assert.match(await panel.textContent(),/Tickets!D52\.482\.49/);
    for(const width of [320,390,1200]){
      await p.setViewportSize({width,height:810});
      assert(await panel.evaluate(el=>[el,el.querySelector('section'),el.querySelector('table')].every(n=>n.scrollWidth<=n.clientWidth+1)));
      if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:path.join(process.env.AUDIT_OUT,'penny-precision-'+width+'.png')});
    }
    await panel.getByRole('button',{name:'Apply',exact:true}).click();
    await panel.waitFor({state:'hidden'});
    assert.deepEqual(await values(),[.83,2.49,0,'MATCH']);
    await press('Control+z');
    assert.deepEqual(await values(),first);
    assert.deepEqual(outbound,[]);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
},{offline:true});
