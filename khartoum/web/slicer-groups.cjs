'use strict';
const fs=require('node:fs'),path=require('node:path');
const {zipSync,unzipSync,strToU8,strFromU8}=require('fflate');
require('./harness.cjs')('Slicers on date groups outside the PivotTable rows and columns',async({p,run,go,press,menu,assert,exportFile,openFile})=>{
  await run(()=>{
    const src=sheet('Sales',[['Day','Venue','Amount'],
      ['2024-01-05','Box office','8'],['2025-01-02','Door','12'],['2025-03-11','Door','20'],
      ['2024-10-09','Box office','40'],['2025-04-02','Door','60']]);
    for(let i=2;i<=6;i++)src.styles['A'+i]={format:'date'};
    loadBook({name:'Calendar',index:0,sheets:[src]});
    const groups=[['Day','months'],['Quarter','quarters'],['Year','years']]
      .map(([name,unit])=>({name,unit,step:1,field:'Day'}));
    putPivot(buildPivotLayout({source:{range:[0,0,2,5],sheet:'Sales'},name:'Ticket sales',
      rowFields:[],colFields:[],pages:[],values:[pivotValue('Amount','SUM')],groups,totals:true}));
    add(sheet('Controls',[]));
  });
  const total=async amount=>assert.equal(await run(()=>model.getCell(1,2,1).text),String(amount));
  for(const [pos,field] of [['B2','Day'],['E2','Quarter'],['H2','Year']]){
    await go(pos);await menu('Insert','Slicer…');
    const dialog=p.locator('dialog.slice-panel');
    await dialog.getByLabel('Field',{exact:true}).selectOption(field);
    await dialog.locator('button.primary').click();
    assert.equal(await dialog.count(),0,await dialog.locator('.problem').allTextContents());
  }
  const button=(name,item)=>p.getByRole('group',{name:'Slicer · '+name,exact:true})
    .getByRole('button',{name:item,exact:true});
  await total(140);
  await button('Year','2025').click();await total(92);
  await button('Quarter','Qtr1').click();await total(32);
  await button('Day','Jan').click();await total(12);
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'CalendarSlicers.xlsx'),file);
  const parts=unzipSync(file),key='xl/pivotCache/pivotCacheDefinition1.xml',xml=strFromU8(parts[key]);
  assert.match(xml,/cacheField name="Day"[^>]*><sharedItems[^>]*count="5"/);
  assert.match(xml,/fieldGroup[^>]*base="0"[^>]*><rangePr groupBy="months"/);
  for(const unit of ['quarters','years'])assert(xml.includes('groupBy="'+unit+'"'));
  await openFile('Grouped.xlsx',file);
  assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
  assert.deepEqual(await run(()=>book.sheets[1].pivotViews[0].groups.map(g=>g.unit).sort()),['months','quarters','years']);
  assert.deepEqual(await run(()=>book.slicerCaches.map(c=>c.items.map(i=>i.groupId))),[[0],[0],[1]]);
  await total(12);
  await button('Day','Clear filter').click();await total(32);
  await button('Quarter','Clear filter').click();await total(92);
  await button('Year','Clear filter').click();await total(140);
  await press('Control+z');await total(92);
  await press('Control+y');await total(140);
  // Older caches can have a parenthesized qualifier on one physical
  // column after its worksheet heading is edited. Retain the caption.
  const edit=xml.replace('name="Amount"','name="Amount (USD)"');
  assert.notEqual(xml,edit);parts[key]=strToU8(edit);
  await openFile('Qualified.xlsx',Buffer.from(zipSync(parts)));
  assert.match(await run(()=>book.importWarnings.join(' ')),/PivotTable field/);
  assert.deepEqual(await run(()=>book.sheets[1].pivotViews[0].values.map(v=>[v.field,v.caption])),[['Amount','Sum of Amount']]);
  await button('Day','Clear filter').click();await total(32);
  const again=await exportFile('Excel workbook (.xlsx)');
  await openFile('Verified.xlsx',again);
  await button('Quarter','Clear filter').click();await total(92);
  // Unrelated headings, ambiguous collisions and reordering never
  // authorize a positional replacement.
  assert.deepEqual(await run(()=>{
    return [['Amount','Location','Day'],['Other','Venue','Day'],['Amount','Venue','Amount (USD)'],['Venue','Amount','Day']].map(cols=>{
      const next={sheets:[sheet('Data',[cols])]};
      const nodes=cols.map(()=>document.createElement('dummy'));
      const fields=['Amount (USD)','Venue','Day'].map(field=>({field}));
      return !!reconcilePivotHeading(next,{sheet:'Data',range:[0,0,2,1]},fields,nodes);
    });
  }),[false,false,false,false]);
});
