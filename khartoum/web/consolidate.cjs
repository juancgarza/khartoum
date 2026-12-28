const fs=require('node:fs'),{strFromU8,unzipSync}=require('fflate');
require('./harness.cjs')('Consolidate with labels, positions, links, snapshots and saved sources',async({p,assert,go,press,run,menu,exportFile,openFile})=>{
  await run(()=>loadBook({name:'Racing',index:0,sheets:[
    sheet("First meet",[['Event','North','South'],['Sprint','120','90'],['Relay','60','70']]),
    sheet('Finals',[['Event','South','West','NORTH'],['Relay','15','22','19'],['Hurdles','84','75','9'],['Sprint','6','30','15']]),
    sheet('Cards',[['Report']])
  ]}));
  const panel=p.getByRole('dialog',{name:'Consolidate'}),get=s=>panel.getByLabel(s,{exact:true});
  const make=()=>panel.locator('button.primary').click(),send=name=>panel.getByRole('button',{name,exact:true}).click();
  await go('A1:C3');await menu('Data','Consolidate…');
  assert.ok(await get('Top row').isChecked()&&await get('Left column').isChecked());
  await get('Range to add').fill('A1:D4');await send('Add range');
  assert.match(await panel.locator('.analysis-size').textContent(),/2 sources · 4 rows × 4 columns/);
  assert.deepEqual(await panel.locator('tr:nth-child(2) td').allTextContents(),['135','96','30']);
  if(process.env.SHOTS){
    await p.screenshot({path:'/tmp/kh-consolidate.png'});
    await p.setViewportSize({width:390,height:830});
    await p.screenshot({path:'/tmp/kh-consolidate-small.png'});
    await p.setViewportSize({width:1320,height:884});
  }
  await make();
  assert.deepEqual(await run(()=>values.slice(0,4).map(r=>r.slice(0,4))),[
    ['Event','North','South','West'],['Sprint','135','96','30'],['Relay','79','85','22'],['Hurdles','9','84','75']]);
  assert.equal(await run(()=>raw(1,1)),"=SUM('First meet'!$B$2,Finals!$D$4)");
  await run(()=>{switchTo(1);writeCells(()=>set(3,3,'125'));switchTo(3)});
  assert.equal(await run(()=>valueAt(1,1)),'245');
  await menu('Data','Consolidate…');
  await get('Output').selectOption('here');await get('Top left cell').fill('C2');await make();
  assert.match(await panel.locator('.problem').textContent(),/occupied/);
  await press('Escape');
  await run(()=>switchTo(2));await menu('Data','Consolidate…');
  await get('Source ranges').fill("'First meet:Finals'!B2:C3");
  await get('Top row').uncheck();await get('Left column').uncheck();await get('Create links to source data').uncheck();
  await get('Function').selectOption('average');await get('Output').selectOption('here');
  await get('Top left cell').fill('C4');await make();
  assert.equal(await run(()=>raw(2,3)),'67.5');
  await run(()=>{switchTo(1);writeCells(()=>set(1,1,'25'));switchTo(2)});
  assert.equal(await run(()=>valueAt(2,3)),'67.5');
  await run(()=>switchTo(3));
  const bytes=await exportFile('Excel workbook (.xlsx)'),files=unzipSync(bytes);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Consolidate.xlsx',bytes);
  assert.match(strFromU8(files['xl/worksheets/sheet4.xml']),/<dataConsolidate function="sum" topLabels="1" leftLabels="1" link="1"><dataRefs count="2">/);
  await openFile('Rounds.xlsx',bytes);await p.waitForFunction(()=>book.name==='Rounds');
  assert.equal(await run(()=>valueAt(1,1)),'245');
  assert.equal(await run(()=>valueAt(2,2)),'95');
  assert.deepEqual(await run(()=>current().consolidation),{op:'sum',left:true,top:true,link:true,ranges:[{ref:"'First meet'!A1:C3"},{ref:'Finals!A1:D4'}]});
  assert.deepEqual(await run(()=>book.sheets[2].consolidation),{op:'average',left:false,top:false,link:false,ranges:[{ref:"'First meet'!B2:C3"},{ref:'Finals!B2:C3'}]});
  await menu('Data','Consolidate…');
  assert.equal(await get('Source ranges').inputValue(),"'First meet'!A1:C3\nFinals!A1:D4");
  await get('Source ranges').fill('Finals!A1:C3\nFinals!A1:C3');await make();
  assert.match(await panel.locator('.problem').textContent(),/duplicate/);
  await get('Source ranges').fill("Finals!A1:D4");await get('Function').selectOption('countNums');
  await send('Preview');assert.equal(await panel.locator('td').first().textContent(),'1');
  await press('Escape');
  await run(()=>{switchTo(1);tabMenu(document.querySelector('#tabs .on'),1)});
  await p.locator('#menu').getByText('Rename',{exact:true}).click();
  await p.fill('#entry',"Final day");await p.click('#confirm');
  assert.equal(await run(()=>book.sheets[3].consolidation.ranges[1].ref),"'Final day'!A1:D4");
});
