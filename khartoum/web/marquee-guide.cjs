'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url');
const guideFile=require('./guide-file.cjs');

require('./harness.cjs')('Portable Marquee · offline settlement, fixed checks, private exports and original snapshot',
async({p,run,assert,press,file})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-marquee-'));
  try{
    const outbound=[];
    p.on('request',r=>{if(/^https?:/i.test(r.url()))outbound.push(r.url())});
    await p.context().setOffline(true);
    const guide=guideFile(file,folder,'sources');
    const desk=p.locator('.agent-workbench[open]');
    const button=name=>desk.getByRole('button',{name,exact:true});
    const click=name=>button(name).click({timeout:5000});
    const sourceState=()=>run(()=>[book.sheets.length,valueAt(4,4),workbookSnapshots.has(book)]);
    const shot=async tag=>{
      if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:path.join(process.env.AUDIT_OUT,'marquee-'+tag+'.png')});
    };
    await p.goto(pathToFileURL(guide).href);
    await button('Preview saved inputs').waitFor({timeout:8000});
    assert.deepEqual(await sourceState(),[1,'#REF!',true]);
    const initial=await run(()=>serializeBook());
    assert.deepEqual(await run(async()=>{
      const html=await portableFile().text();
      return [workbookSnapshots.has(openPortableFile(html)),html.includes('<script id="kh-program" data-sources-tour>')];
    }),[false,false]);
    assert.match(await desk.innerText(),/confirm its \$2,924 share/);
    await shot('welcome');
    await click('Preview saved inputs');
    await button('Run checks').waitFor({timeout:7000});
    const save=p.waitForEvent('download');await click('Save checks');
    const rules=JSON.parse(fs.readFileSync(await (await save).path(),'utf8'));
    const job=JSON.parse(fs.readFileSync(path.join(process.env.KH_EXAMPLES||path.join(__dirname,'../examples'),'Marquee.khrecipe.json')));
    assert.deepEqual(rules,job);
    const apply=button('Reconnect 9 formulas');
    assert(await apply.isDisabled());
    for(const width of [390,768,1200]){
      await p.setViewportSize({width,height:810});
      await shot(width);
      const overflow=await desk.evaluate(el=>[el,el.querySelector('.aw-view'),el.querySelector('.aw-source-review')]
        .filter(n=>n.scrollWidth>n.clientWidth+1).map(n=>[n.className,n.clientWidth,n.scrollWidth]));
      assert.deepEqual(overflow,[]);
    }
    await click('Run checks');
    assert.match(await desk.innerText(),/Now 0 of 35.*Proposed 35 of 35 passed/);
    assert(await apply.isDisabled());
    await desk.getByRole('checkbox',{name:/Copy these saved inputs/}).check();
    assert.equal(await run(()=>serializeBook()),initial);
    await apply.click({timeout:6000});
    await desk.waitFor({state:'detached',timeout:8000});
    assert.deepEqual((await sourceState()).slice(0,2),[3,'2924']);
    await press('Control+z');assert.equal(await run(()=>serializeBook()),initial);
    await run(()=>storageState.pending);
    await p.reload();await p.waitForFunction(()=>window.khartoumReady);
    assert.equal(await desk.count(),0);
    assert.deepEqual(await sourceState(),[1,'#REF!',false]);
    await p.click('#file');await p.getByText('Open original snapshot…',{exact:true}).click();
    await p.getByRole('button',{name:'Open copy',exact:true}).click({timeout:6000});
    assert.deepEqual(await sourceState(),[1,'#REF!',true]);
    assert.equal(await run(()=>agentSession({savedLinks:true}).call('preview_links').comparison.after),29);
    assert.deepEqual(outbound,[]);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
});
