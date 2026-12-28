'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Get & Transform editor, type safety, join, rollbacks and saved connections',async({p,run,assert,menu,press,exportFile,openFile})=>{
  await run(()=>loadBook({name:'Results',index:0,sheets:[
    sheet('Entries',[['Key','Course','Units','Price'],['A','Hill','8','5'],['B','Pine','6','4'],['A','Hill','5','2'],['C','Sea','7','3']]),
    sheet('Courses',[['Key','State'],['A','MI'],['B','CA'],['D','GA']])
  ]}));
  const editor=p.locator('.transform-editor[open]'),settings=p.locator('.query-settings[open]'),src=p.locator('.query-input[open]');
  const label=(root,name)=>root.getByLabel(name,{exact:true});
  const button=(root,name)=>root.getByRole('button',{name,exact:true}).click();
  const values=()=>editor.locator('tbody tr').evaluateAll(rows=>rows.map(row=>[...row.cells].slice(1).map(c=>c.textContent)));
  const ready=async(step=0)=>{
    await p.waitForFunction(index=>{
      const e=document.querySelector('.transform-editor[open]');
      return e?.querySelector('.query-result[aria-busy=false]')&&e.querySelector('.query-stage.current-step button')?.ariaLabel.startsWith('Preview '+index+' ');
    },step);
    assert.equal(await editor.locator('.problem').innerText(),'');
  };
  const choose=async(category,key)=>label(editor,category).selectOption(key);
  const add=()=>button(settings,'Add step');
  await menu('Data','Get & Transform…');await ready();
  assert.equal((await values()).length,4);
  await button(editor,'Select Units');
  await choose('Add column','formula');
  await label(settings,'New column').fill('Amount');
  await label(settings,'Column formula').fill('=[@Units]*[@Price]');
  await add();await ready(1);
  assert.deepEqual((await values()).map(r=>r[4]),['40','24','10','21']);
  await button(editor,'Clear selection');await button(editor,'Select Key');
  await choose('Combine','join');
  await label(src,'Source type').selectOption('sheet');
  await label(src,'Input data').selectOption({label:'Courses'});
  await button(src,'Use source');
  await settings.getByLabel('Key',{exact:true}).last().uncheck();
  await label(settings,'Prefix').fill('');
  await add();await ready(2);
  assert.deepEqual((await values()).map(r=>r[5]),['MI','CA','MI','null']);
  await choose('Reshape','group');await label(settings,'Aggregate').selectOption('sum');
  await label(settings,'Measure column').selectOption('Amount');await label(settings,'Measure name').fill('Total');
  await button(settings,'Add measure');
  await settings.getByLabel('Measure name',{exact:true}).last().fill('Count');
  await add();await ready(3);
  assert.deepEqual(await values(),[['A','50','2'],['B','24','1'],['C','21','1']]);
  await choose('Rows','sort');
  await label(settings,'Order for Key').selectOption('desc');await add();await ready(4);
  assert.deepEqual((await values())[0],['C','21','1']);
  await button(editor,'Up');await ready(3);assert.equal((await values()).length,4);
  await button(editor,'Down');await ready(4);assert.equal((await values()).length,3);
  await button(editor,'Edit');await label(settings,'Order for Key').selectOption('asc');await button(settings,'Update step');await ready(4);
  await button(editor,'Preview 2 Merge queries');await ready(2);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-query.png'});
  await label(editor,'Query name').fill('Totals');await button(editor,'Load');
  await p.waitForFunction(()=>current().name==='Totals');
  assert.equal(await run(()=>valueAt(1,1)),'50');
  assert.equal(await run(()=>current().query.plan.steps.length),4);
  await run(async()=>{change(()=>put(book.sheets[0],2,1,'9'));await refreshQueries()});
  assert.equal(await run(()=>valueAt(1,1)),'55');
  await p.click('#undo');assert.equal(await run(()=>valueAt(1,1)),'50');
  await p.click('#redo');
  await menu('Data','Edit transformation…');await ready(4);
  await button(editor,'Delete');await ready(3);await button(editor,'Update sheet');
  await editor.waitFor({state:'detached'});assert.equal(await run(()=>current().query.plan.steps.length),3);
  await menu('Data','Get & Transform…');await ready();
  await button(editor,'Change source');await label(src,'Source type').selectOption('file');
  await label(src,'Choose a local file').setInputFiles({name:'Events.csv',mimeType:'text/csv',buffer:Buffer.from(
    'ID,Date,Oct,Nov,Text\n00127,2024-12-01,2,7,=3*5\n00086,2024-12-04,1,,@SUM(A1)\n'
  )});
  await button(src,'Use source');await ready();
  await button(editor,'Select Date');await choose('Columns','type');await label(settings,'Data type').selectOption('date');
  await add();await ready(1);
  await button(editor,'Clear selection');await button(editor,'Select Oct');await button(editor,'Select Nov');
  await choose('Columns','type');await add();await ready(2);
  await choose('Reshape','unpivot');await label(settings,'Attribute column').fill('Month');await add();await ready(3);
  assert.deepEqual(await values(),[['00127','2024-12-01','=3*5','Oct','2'],['00127','2024-12-01','=3*5','Nov','7'],['00086','2024-12-04','@SUM(A1)','Oct','1']]);
  await button(editor,'Clear selection');await button(editor,'Select Month');await button(editor,'Select Value');
  await choose('Reshape','pivot');await add();await ready(4);
  await label(editor,'Load to').selectOption('save');await label(editor,'Query name').fill('Events');
  if(process.env.SHOTS){
    await p.setViewportSize({width:390,height:844});
    await p.screenshot({path:'/tmp/kh-query-mobile.png'});
    assert(await editor.evaluate(el=>el.scrollWidth<=el.clientWidth));
    await p.setViewportSize({width:1320,height:884});
  }
  await button(editor,'Save connection');await editor.waitFor({state:'detached'});
  assert.equal(await run(()=>book.transforms[0].name),'Events');
  await menu('Data','Queries & Connections…');await button(p.locator('.query-manager'),'Load');await ready();
  await label(editor,'Query name').fill('Calendar');await button(editor,'Load');await editor.waitFor({state:'detached'});
  assert.deepEqual(await run(()=>[valueAt(0,1),valueAt(2,1),valueAt(3,1),valueAt(4,1),valueAt(2,2)]),['00127','=3*5','2','7','@SUM(A1)']);
  assert.equal(await run(()=>model.getCell(book.index,2,2).type),1);
  const raw=await run(()=>serializeBook());
  await run(()=>loadBook({name:'Blank',index:0,sheets:[sheet('One',[])]}));
  await openFile('Roundtrip.khartoum',Buffer.from(raw));await p.waitForFunction(()=>book.transforms?.length===1);
  await run(()=>refreshQueries(book.sheets));
  assert.equal(await run(()=>valueAt(0,1)),'00127');
  const file=await exportFile('Excel workbook (.xlsx)');
  const metadata=strFromU8(unzipSync(file)['customXml/item1.xml']);
  assert(!metadata.includes('Events.csv')&&!metadata.includes('00127')&&!metadata.includes('@SUM'));
  assert(metadata.includes('Entries')&&metadata.includes('Courses'));
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Transformed.xlsx',file);
  await openFile('Transformed.xlsx',file);await p.waitForFunction(()=>book.name==='Transformed');
  assert.equal(await run(()=>valueAt(2,1)),'=3*5');
  assert.deepEqual(await run(()=>[book.sheets[2].query?.source,!!current().query,!!book.transforms]),['transform',false,false]);
  await run(()=>refreshQueries(book.sheets));
});
