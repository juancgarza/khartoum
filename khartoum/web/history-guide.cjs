'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url'),guideFile=require('./guide-file.cjs');
require('./harness.cjs')('Portable history · fictional versions in memory, reviewed interval, first-run isolation, English and Spanish',
async({p,file,run,menu,assert,press,go})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-history-'));
  const requests=[];
  p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.resourceType())});
  try{
    await p.context().setOffline(true);
    const guide=guideFile(file,folder,'history');
    const dialog=p.getByRole('dialog',{name:'Show changes',exact:true});
    const profile=p.getByRole('dialog',{name:'Explain interval',exact:true});
    const btn=(el,name)=>el.getByRole('button',{name,exact:true});
    const inspect=()=>run(async()=>({book:serializeBook(),saved:(await libraryEntries(true)).length,undo:undo.length}));
    const shot=async tag=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)
      await p.screenshot({path:path.join(process.env.AUDIT_OUT,'hist-tour-'+tag+'.png')})};
    await p.goto(pathToFileURL(guide).href);
    await dialog.locator('.hs-grid').waitFor({timeout:45000});
    const first=await inspect();assert.equal(first.saved,0);
    assert.equal(await dialog.locator('.hs-delta').innerText(),'−$240.00');
    assert.match(await dialog.innerText(),/Opening terms → Price cut/);
    assert.match(await dialog.innerText(),/Example/);
    await shot('open');
    await btn(dialog,'Explain interval…').click();
    const allow=profile.getByRole('checkbox',{name:/Allow formula access/});
    assert(!await allow.isChecked());await allow.check();await btn(profile,'Explain change').click();
    await profile.locator('.ch-results').waitFor({timeout:35000});
    assert.match(await profile.innerText(),/Inputs!C6/);
    assert.equal(await profile.getByRole('button',{name:/apply|review restoring/i}).count(),0);
    await shot('why');
    await btn(profile,'Back to changes').click();
    await dialog.locator('.hs-interval').nth(1).click();
    assert.equal(await dialog.locator('.hs-delta').innerText(),'−$40.00');
    await p.setViewportSize({width:360,height:820});await shot('phone');
    assert.equal(await dialog.evaluate(el=>el.scrollWidth-el.clientWidth),0);
    await p.setViewportSize({width:1200,height:840});
    await press('Escape');assert.deepEqual(await inspect(),first);
    await run(()=>storageState.pending);await p.reload();await p.waitForFunction(()=>window.khartoumReady);
    assert.equal(await dialog.count(),0);assert.deepEqual(await inspect(),first);
    await go('Settlement!E5');
    for(const [question,expected] of [['When did E5 change?','Settlement!E5'],['¿Cuándo cambió E5?','Settlement!E5'],
      ['Show the history of A5:E8','Settlement!A5:E8'],['Ver historial de A5:E8','Settlement!A5:E8']]){
      await menu('Review','Ask Khartoum…');
      const ask=p.getByLabel('Ask Khartoum',{exact:true});await ask.fill(question);await ask.press('Enter');
      await dialog.getByText(/no saved versions here/).waitFor();
      await btn(dialog,'Try Encore history').click();await dialog.locator('.hs-grid').waitFor({timeout:35000});
      assert.equal(await dialog.locator('.hs-heading h3').innerText(),'Example · '+expected);
      await press('Escape');assert.deepEqual(await inspect(),first);
    }
    assert.deepEqual(requests,[]);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
});
