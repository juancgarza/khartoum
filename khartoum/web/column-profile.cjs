'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Column quality, distribution, profile report, visibility and query drill-down',
async({p,assert,run,go,menu,press,exportFile,openFile})=>{
  const panel=p.locator('dialog.column-profile[open]'),query=p.locator('dialog.transform-editor[open]');
  const button=name=>panel.getByRole('button',{name,exact:true});
  const click=label=>button(label).click();
  const ready=()=>panel.locator('.cp-body[aria-busy=false] .cp-view h3').waitFor({timeout:7000});
  const quality=()=>panel.locator('.cp-quality dd').evaluateAll(dds=>dds.map(el=>el.firstChild.nodeValue));
  const stats=()=>panel.locator('.cp-stats div').evaluateAll(items=>Object.fromEntries(items.map(el=>[el.firstChild.textContent,el.lastChild.textContent])));
  const shot=async name=>{if(process.env.AUDIT_OUT&&process.env.SHOTS)await p.screenshot({path:process.env.AUDIT_OUT+'/'+name+'.png'})};
  const open=async()=>{await menu('Data','Column profile…');await ready()};
  const choose=async name=>panel.locator('.cp-item').filter({hasText:name}).click();
  const address=()=>p.inputValue('#address');
  const freq=()=>panel.locator('.cp-freq').evaluateAll(items=>items.map(el=>[el.firstElementChild.textContent,el.lastElementChild.textContent]));
  const currentCells=ids=>run(line=>line.split(' ').map(id=>model.getCell(book.index,position(id)[1]+1,position(id)[0]+1)?.text),ids);
  await run(()=>loadBook(matineeWorkbook()));await go('Orders!C3');await open();
  assert.equal(await panel.locator('.cp-title').innerText(),'BoxOffice');
  assert.equal(await panel.locator('h3').innerText(),'Seats');
  assert.equal((await stats()).Sum,'95');
  assert.equal((await quality())[0],'22');
  await shot('column-profile');
  await choose('Date');
  assert.deepEqual(await quality(),['22','0','0','6','0']);
  assert.equal(await panel.locator('.cp-type').innerText(),'Date');
  await choose('Gross');assert.equal((await stats()).Sum,'2,358');
  await choose('Section');
  assert.deepEqual(await freq(),[['Circle','9'],['Stalls','7'],['Gallery','6']]);
  await choose('Receipt');
  assert.deepEqual(await quality(),['22','0','0','22','22']);
  await click('Add report sheet');
  const expected=['Column','Seats','22','95','2358','BoxOffice','Yes'];
  const report=()=>currentCells('A1 A4 C4 K4 K6 T6 V6');
  assert.deepEqual(await report(),expected);
  await press('Control+z');assert.equal(await run(()=>book.sheets.length),3);
  await press('Control+y');assert.deepEqual(await report(),expected);
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/ColumnProfile.xlsx',file);
  await openFile('ColumnProfile.xlsx',file);
  await p.waitForFunction(()=>book.name==='ColumnProfile');await go("'Column profile'!A1");
  assert.deepEqual(await report(),expected);
  await run(()=>{
    const s=sheet('Sales team',[
      ['Seller','Hidden','Amount'],['É','skip','5'],['x','skip','999'],
      ['e\u0301','skip','=1/0'],['É','skip','=""'],['Ana','skip','7'],['','skip',''],['Ana','skip','5']
    ]);
    s.hiddenCols=[1];s.hiddenRows=[2];loadBook({name:'Spelling',index:0,sheets:[s]});
  });
  await go('A1:C8');await open();
  assert.match(await panel.locator('.cp-meta').innerText(),/6 rows visible · 2 columns · 1 hidden row · 1 hidden column/);
  assert.deepEqual(await quality(),['5','0','1','3','1']);
  await panel.getByLabel('Match case').uncheck();await ready();
  assert.deepEqual(await quality(),['5','0','1','2','0']);
  assert.deepEqual(await freq(),[['É','3'],['Ana','2']]);
  await choose('Amount');
  assert.deepEqual(await quality(),['3','1','2','2','1']);
  assert.equal((await stats())['Empty strings'],'1');
  assert.equal((await stats()).Sum,'17');
  await shot('column-issues');
  await p.setViewportSize({width:390,height:760});
  assert(await panel.evaluate(el=>el.scrollWidth<=el.clientWidth+1&&el.getBoundingClientRect().right<=innerWidth));
  await shot('column-mobile');
  await panel.getByLabel('Profile column').selectOption('0');
  assert.deepEqual(await quality(),['5','0','1','2','0']);
  await panel.getByLabel('Profile column').selectOption('1');
  await click('First error · C4');assert.equal(await address(),'C4');
  await p.setViewportSize({width:1320,height:884});await go('A1:C8');await open();
  await panel.getByLabel('First row has headings').uncheck();await ready();
  assert.equal(await panel.locator('h3').innerText(),'A');
  assert.deepEqual(await quality(),['6','0','1','4','2']);
  await panel.locator('.cp-freq').first().click();assert.equal(await address(),'A2');
  await run(()=>{
    const s=sheet('Metrics',[['Id','Group'],...seq(8100).map(i=>[String(i+1),i<8000?'A':'B'])]);
    loadBook({name:'Sampling',index:0,sheets:[s]});
  });
  await go('A1:B8101');await open();
  assert.match(await panel.locator('.cp-meta').innerText(),/1,000 rows of 8,100/);
  assert.equal((await stats()).Sum,'500,500');
  await panel.getByLabel('Rows to profile').selectOption('full');await ready();
  assert.equal((await stats()).Sum,'32,809,050');
  await choose('Group');assert.deepEqual(await freq(),[['A','8,000'],['B','100']]);
  await panel.locator('.cp-freq').last().click();assert.equal(await address(),'B8002');
  await run(()=>loadBook({name:'Query profile',index:0,sheets:[sheet('Metrics',[
    ['Id','Group'],...seq(114).map(i=>[String(i+1),i<111?'Gold':'Silver'])
  ])]}));
  await go('A1:B115');await menu('Data','Get & Transform…');
  await query.getByRole('button',{name:'Select Group'}).click();
  await query.getByRole('button',{name:'Column profile…'}).click();await ready();
  assert.equal(await panel.locator('h3').innerText(),'Group');
  assert.equal(await button('Add report sheet').count(),0);
  assert.deepEqual(await freq(),[['Gold','111'],['Silver','3']]);
  await panel.locator('.cp-freq').last().click();
  assert.deepEqual(await run(()=>[document.activeElement.textContent,document.activeElement.parentNode?.cells?.[0].textContent]),['Silver','112']);
  await press('Escape');
});
