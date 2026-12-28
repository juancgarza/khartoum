'use strict';
const fs=require('node:fs');
// In the previous workbook protocol cell data, hyperlinks and the results
// of expressions used adjacent 128-sheet bands. Check all three together.
require('./harness.cjs')('Workbook addresses, names, links and query results across 1,024 sheets',
async({run,p,assert,exportFile,openFile,go,press})=>{
  p.setDefaultTimeout(90000);
  await run(()=>{
    const tabs=seq(1024).map(i=>sheet('Stage '+(i+1),[[String(i+1)]]));
    const names=[{name:'Ticket',scope:null,formula:'3'},
      {name:'Ticket',scope:128,formula:'$A$1+1'},
      {name:'Ticket',scope:1023,formula:'$A$1+2'}];
    put(tabs[0],1,0,"='Stage 129'!Ticket+'Stage 1024'!Ticket+Ticket");
    put(tabs[0],2,0,"=SUM('Stage 1:Stage 1024'!A1)");
    put(tabs[0],3,0,'=SHEETS()');
    put(tabs[128],1,0,'=Ticket');
    put(tabs[256],1,0,"='Stage 1024'!A1+1");
    put(tabs.at(-1),1,0,'=HYPERLINK("https://example.org/","End")');
    put(tabs.at(-1),2,0,'=SHEET()');
    put(tabs.at(-1),3,0,'=Ticket');
    loadBook({name:'Stages',index:0,names,sheets:tabs});
  });
  const snapshot=()=>run(()=>{
    const read=(tab,x)=>model.getCell(tab,1,x+1)?.text;
    return [book.sheets.length,read(0,1),read(0,2),read(0,3),read(128,1),read(256,1),read(1023,1),
      model.getCell(1023,1,2)?.link?.target,read(1023,2),read(1023,3)];
  });
  const before=[1024,'1159','524800','1024','130','1025','End','https://example.org/','1024','1026'];
  assert.deepEqual(await snapshot(),before);
  await run(()=>openNavigation());
  const pane=p.locator('#navigationPane');
  assert.equal(await pane.locator('[aria-level="1"]').count(),1024);
  await pane.getByRole('searchbox').fill('stage 1024');
  assert.equal(await pane.locator('[aria-level="1"]').count(),1);
  await press('Enter');assert.equal(await run(()=>book.index),1023);
  await pane.getByRole('button',{name:'Close Navigation'}).click();
  await go('A1');await p.keyboard.type('7');await press('Enter');
  assert.deepEqual(await snapshot(),[1024,'142','523783','1024','130','8','End','https://example.org/','1024','9']);
  const preview=await run(async()=>{
    const out=await previewFunction({i:1023,x:4,y:0},'=SUM(A1,Ticket)',['A1','Ticket'],new AbortController().signal);
    return out.result[0].text;
  });
  assert.equal(preview,'16');
  await press('Control+z');assert.deepEqual(await snapshot(),before);
  await run(()=>switchTo(0));
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Stages.xlsx',file);
  await openFile('Many tabs.xlsx',file);await p.waitForFunction(()=>book.name==='Many tabs',null,{timeout:90000});
  assert.deepEqual(await snapshot(),before);
  const limits=await run(()=>{
    const out=[];
    try{add(sheet('Overflow',[]))}catch(e){out.push(e.message)}
    const next={name:'Overflow',index:0,sheets:[...book.sheets,sheet('Overflow',[])]};
    try{validateWorkbook(next)}catch(e){out.push(e.message)}
    return [out.length,book.sheets.length];
  });
  assert.deepEqual(limits,[2,1024]);
});
