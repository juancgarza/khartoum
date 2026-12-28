'use strict';
const fs=require('node:fs'),{join}=require('node:path');
require('./harness.cjs')('Worksheet relationships, focused diagrams, Excel reports, protected ranges and recipe replay',
async({p,run,go,assert,menu,press,openFile})=>{
  const map=p.locator('dialog.worksheet-links[open]');
  const button=label=>map.getByRole('button',{name:label,exact:true});
  const field=label=>map.getByLabel(label,{exact:true});
  const open=async()=>{await menu('Audit','Worksheet relationships…');await map.waitFor()};
  const close=async()=>{await button('Done').click();await map.waitFor({state:'hidden'})};
  const read=()=>run(()=>[serializeBook(),undo.length]);
  const load=async name=>{
    await openFile(name+'.xlsx',fs.readFileSync(join(__dirname,'../examples',name+'.xlsx')));
    await p.waitForFunction(name=>book.name===name,name);
  };
  async function save(name){
    const pending=p.waitForEvent('download',{timeout:30000});
    await button(name).click();
    assert.equal(await map.locator('.problem').innerText(),'');
    return fs.readFileSync(await (await pending).path());
  }
  const shot=async name=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,name+'.png')});
  };
  const requests=[];p.on('request',r=>{if(/^https?:/.test(r.url()))requests.push(r.resourceType())});
  const summary=()=>map.locator('.wl-summary strong').allTextContents();
  await load('Playbill');
  const before=await read();
  await open();
  assert.deepEqual(await summary(),['4','3','40']);
  assert.equal(await field('Link direction').isDisabled(),true);
  assert.equal(await map.locator('.wl-node').count(),4);
  assert.equal(await map.locator('svg g.wl-current').count(),1);
  const row=map.locator('.wl-pair');
  assert.deepEqual(await row.locator('strong').allTextContents(),['20','20','20']);
  await row.nth(2).focus();await press('Enter');
  assert.equal(await row.nth(2).getAttribute('aria-pressed'),'true');
  assert(await button('Mar!A3').count());
  await button('Next ranges').click();assert.match(await map.locator('.wl-examples .wl-paging').innerText(),/7–12/);
  await button('Previous ranges').click();
  const first=button('Focus on Jan'),start=await first.boundingBox();
  const path=map.locator('.wl-board g').filter({hasText:'Jan → Quarter'}).locator('.wl-stroke'),d=await path.getAttribute('d');
  await p.mouse.move(start.x+20,start.y+20);await p.mouse.down();
  await p.mouse.move(start.x-35,start.y+20,{steps:6});await p.mouse.up();
  assert.notEqual(await path.getAttribute('d'),d);
  assert.equal(await field('Focus sheet').inputValue(),'all');
  await button('Reset').click();
  const line=map.locator('.wl-board g').filter({hasText:'Feb → Quarter'}).locator('.wl-hit');
  // A horizontal SVG stroke has a zero-height bounding rectangle.
  const [x,y]=await line.evaluate(el=>{
    const point=el.getPointAtLength(el.getTotalLength()/2).matrixTransform(el.getScreenCTM());
    return [point.x,point.y];
  });
  await p.mouse.click(x,y);
  assert.equal(await row.nth(1).getAttribute('aria-pressed'),'true');
  await shot('relationships-playbill');
  const report=await save('Excel report');
  if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,'SheetLinks.xlsx'),report);
  assert.deepEqual(await read(),before);
  await button('Focus on Quarter').click();
  await field('Link direction').selectOption('precedents');await field('Link levels').selectOption('1');
  const job=JSON.parse(await save('Save recipe'));
  assert.deepEqual(job,{format:'khartoum.recipe/v1',steps:[{tool:'worksheet_links',args:{sheet:'Quarter',direction:'precedents',depth:1}}]});
  await field('Link direction').selectOption('dependents');
  assert.deepEqual(await summary(),['1','0','0']);
  assert.match(await map.locator('.wl-empty').innerText(),/No cross-sheet/);
  await button('Reset').click();
  await p.setViewportSize({width:390,height:800});
  await p.waitForFunction(()=>document.querySelector('.wl-node').offsetWidth<140);
  assert(await map.evaluate(el=>el.scrollWidth<=el.clientWidth));
  assert(await map.locator('.wl-frame').evaluate(el=>el.scrollWidth<=el.clientWidth&&el.scrollHeight<=el.clientHeight+1));
  await shot('relationships-phone');
  await row.nth(1).click();await button('Feb!A3').first().click();
  await map.waitFor({state:'hidden'});
  assert.deepEqual(await run(()=>[current().name,selectionAddress()]),['Feb','A3']);
  await p.setViewportSize({width:1320,height:884});
  await p.click('#agent');
  const work=p.locator('.agent-workbench[open]');
  const click=label=>work.getByRole('button',{name:label,exact:true}).click();
  await click('Recipes');
  await work.locator('input[type=file]').setInputFiles({
    name:'Relationships.khrecipe.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(job))
  });
  await work.getByRole('button',{name:'Remove step 1 · Worksheet relationships',exact:true}).waitFor();
  await click('Run recipe');
  const table=work.getByRole('table',{name:'Step 1 · Worksheet relationships'});
  await table.waitFor();
  assert.equal(await table.locator('tbody tr').count(),3);
  assert.match(await table.innerText(),/Mar!A3/);
  await table.getByRole('button',{name:'Quarter!A3'}).first().click();
  assert.deepEqual(await run(()=>[current().name,selectionAddress()]),['Quarter','A3']);
  await openFile('Relationships.xlsx',report);
  await p.waitForFunction(()=>current().name==='Links');
  assert.deepEqual(await run(()=>book.sheets.map(s=>s.name)),['Links','Worksheets','References']);
  assert.deepEqual(await run(()=>current().rows[5]),['Jan','Quarter','20','28','Jan!A3','Quarter!A3','No']);
  assert.equal(await run(()=>book.sheets[2].rows.length),89);
  assert(await run(()=>model.inputs.every(rows=>![...rows.values()].some(v=>v.startsWith('=')))));
  await load('Projector');await open();
  assert.deepEqual(await summary(),['4','9','4,436']);
  assert.equal(await map.locator('.wl-mutual').count(),4);
  await button('Next links').click();
  assert.equal(await row.count(),3);await button('Previous links').click();
  await field('Focus sheet').selectOption({label:'Plan'});
  await field('Link direction').selectOption('dependents');await field('Link levels').selectOption('1');
  assert.equal(await row.count(),3);
  await field('Link levels').selectOption('2');assert.equal((await summary())[1],'9');
  await close();
  // The map must recalculate after an edit. Sheet names that start with
  // an equals sign stay literal in the isolated report.
  await run(()=>loadBook({name:'Boundary',index:1,sheets:[
    sheet('=2+3',[['42']]),sheet('Output',[["='=2+3'!A1"]]),{...sheet('Private',[['=Output!A1']]),hidden:true}
  ]}));
  await open();assert.deepEqual(await summary(),['2','1','1']);
  const copy=await save('Excel report');
  if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,'SheetLiteral.xlsx'),copy);
  await close();await go('A1');await press('Delete');
  await open();assert.deepEqual(await summary(),['2','0','0']);
  await close();await press('Control+z');await open();assert.deepEqual(await summary(),['2','1','1']);await close();
  await openFile('Literal.xlsx',copy);await p.waitForFunction(()=>current().name==='Links');
  assert.equal(await run(()=>valueAt(0,5)),'=2+3');
  assert(await run(()=>model.inputs.every(rows=>![...rows.values()].some(v=>v.startsWith('=')))));
  assert(!await run(()=>serializeBook().includes('Private')));
  assert.deepEqual(requests,[]);
});
