'use strict';
const fs=require('node:fs');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Data tables, Goal Seek, saved scenarios and summary',async({p,run,go,menu,press,click,assert,exportFile,openFile})=>{
  const start=()=>run(()=>{
    const s=sheet('Model',[
      ['Units','10','','=B4','5','7','10'],
      ['Price','7','','2'],
      ['Expense','20','','10'],
      ['Profit','=B1*B2-B3','','12'],
      ['Margin','=B4/(B1*B2)'],
    ]);
    s.widths={0:128,1:115,2:24};
    s.styles.B4={format:'currency'};
    s.styles.B5={format:'percent'};
    loadBook({name:'Trials',index:0,sheets:[s,sheet('Report',[['=Model!B4-2']])]});
  });
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-'+name+'.png'})};
  const undo=()=>press('Control+z');
  const dialog=p.locator('dialog[open]').last();
  const card=name=>dialog.getByRole('button',{name,exact:true}).click();
  const field=name=>dialog.getByLabel(name,{exact:true});
  const input=(name,v)=>field(name).fill(String(v));
  const open=async label=>{await menu('Data','What-if analysis…');await card(label)};
  const status=async()=>assert.equal(await dialog.locator('.problem').textContent(),'');
  const values=()=>run(()=>[raw(1,0),raw(1,1),numberAt(1,3),numberAt(4,1),numberAt(5,2),numberAt(6,3)]);
  const baseline=['10','7',50,-10,50,100];
  await start();
  await go('D1:G4');await open('Data table');
  await input('Row input cell','B2');await input('Column input cell','$B$1');
  await dialog.locator('.trial-grid td').first().waitFor();await status();
  assert.deepEqual(await values(),['10','7',50,null,null,null]);
  await shot('table-trial');
  await card('Create table');assert.deepEqual(await values(),baseline);
  await undo();assert.equal((await values())[3],null);await press('Control+y');
  assert.deepEqual(await values(),baseline);
  await run(()=>writeCells(()=>set(1,2,'24')));
  assert.deepEqual(await values(),['10','7',46,-14,46,96]);
  await undo();
  await run(()=>writeCells(()=>set(3,1,'4')));
  assert.equal((await values())[3],0);await undo();
  await assert.rejects(run(()=>writeCells(()=>set(4,1,'33'))),/data table/);
  await assert.rejects(run(()=>writeCells(()=>set(5,2,'33'))),/data table/);
  await go('G4');await open('Edit data table');await card('Convert to values');
  assert.equal(await run(()=>raw(4,1)),'-10');await undo();
  await go('E2:G4');await assert.rejects(run(()=>captureRange(true)),/data table/);
  await run(()=>{const clip=captureRange();select(4,6);pasteCells('all',clip)});
  assert.deepEqual(await run(()=>[raw(4,6),raw(6,8)]),['-10','100']);await undo();
  await go('B1');await run(()=>{const clip=captureRange(true);select(1,8);pasteCells('all',clip)});
  assert.deepEqual(await run(()=>[raw(4,1),current().whatIf[0].column,numberAt(1,3),numberAt(6,3)]),
    ['=TABLE($B$2,$B$9)','B9',50,100]);await undo();
  await go('E3');await assert.rejects(run(()=>shiftGrid('row',false)),/shape/);
  await go('A1');await run(()=>shiftGrid('column',false));
  assert.deepEqual(await run(()=>[raw(5,1),numberAt(7,3)]),['=TABLE($C$2,$C$1)',100]);
  await undo();assert.deepEqual(await values(),baseline);
  await go('B4');await open('Goal Seek');
  await input('To value',120);await input('By changing cell','B1');await card('Solve');
  await status();assert.deepEqual(await values(),baseline);
  assert.match(await dialog.locator('.trial-preview').textContent(),/20/);
  await shot('goal-seek');await card('Cancel');assert.deepEqual(await values(),baseline);
  await open('Goal Seek');await input('To value',120);await input('By changing cell','B1');
  await card('Solve');await card('Apply result');
  assert.deepEqual(await values(),['20','7',120,-10,50,100]);await undo();
  assert.deepEqual(await values(),baseline);
  const seek=await run(()=>{
    const formula=seekInput('Report!A1',118,'B1');
    const macro=stageMacro('GOALSEEK B4 120 B1\nASSERT B4 120');
    return [formula.value,macro.count,macro.diff[0].v,raw(1,0)];
  });
  assert.deepEqual(seek,['20',1,'20','10']);
  assert.equal(await run(()=>seekInput('B5','50%','B2').value),'4');
  await run(()=>writeCells(()=>{set(0,6,'10%');set(1,6,'=A7^2')}));
  assert(Math.abs(await run(()=>+seekInput('B7','4%','A7').point)-.2)<1e-8);
  await assert.rejects(run(()=>seekInput('B7','-1','A7')),/No solution/);
  await assert.rejects(run(()=>seekInput('B4','100','B4')),/editable/);
  await assert.rejects(run(()=>seekInput('B4','100','F3')),/editable/);
  await undo();assert.deepEqual(await values(),baseline);
  await go('B1:B3');await open('Scenario Manager');
  await card('Add');await input('Scenario name','Usual');await card('Save scenario');
  await card('Add');await input('Scenario name','Full house');await input('Value for B1','25');
  await input('Value for B2','8');await input('Comment','25 tickets at $8');await card('Save scenario');
  await input('Result cells','B4, B5');
  await dialog.locator('.trial-grid').nth(1).waitFor();
  await status();await shot('scenario-manager');
  assert.deepEqual(await values(),baseline);
  assert.match(await dialog.locator('.trial-preview').textContent(),/180/);
  await card('Show scenario');
  assert.deepEqual(await values(),['25','8',180,-10,50,100]);await undo();
  assert.deepEqual(await values(),baseline);
  await open('Scenario Manager');await card('Edit');await input('Value for B1','24');
  await card('Save scenario');await input('Result cells','B4:B5');await card('Summary sheet');
  assert.deepEqual(await run(()=>[current().name,raw(1,7),raw(2,7),raw(3,7),book.sheets[0].rows[0][1]]),
    ['Scenario Summary','50','50','172','10']);
  await shot('scenario-summary');await undo();assert.deepEqual(await values(),baseline);
  await open('Scenario Manager');await card('Delete');await card('Cancel');
  assert.equal(await run(()=>current().scenarios.length),1);
  await undo();assert.equal(await run(()=>current().scenarios.length),2);
  await go('A1');await run(()=>shiftGrid('row',false,2));
  assert.deepEqual(await run(()=>current().scenarios[0].inputs.map(c=>c.address)),['B3','B4','B5']);
  await undo();
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.CHECK_XLSX)fs.writeFileSync(process.env.CHECK_XLSX,bytes);
  const getXml=buf=>strFromU8(unzipSync(buf)['xl/worksheets/sheet1.xml']);
  const xml=getXml(bytes);
  assert.match(xml,/<f t="dataTable" ref="E2:G4" dt2D="1" dtr="1" r1="B2" r2="B1"/);
  assert.match(xml,/<scenario name="Full house"/);
  assert.doesNotMatch(xml,/\buser=|t="array"/);
  const flat=getXml(Buffer.from(await run(()=>toBase64(excelBytes(true))),'base64'));
  assert.doesNotMatch(flat,/<(?:scenarios|f)\b/);
  await openFile('Trials reopen.xlsx',bytes);
  await p.waitForFunction(()=>book.name==='Trials reopen');
  assert.deepEqual(await values(),baseline);
  assert.equal(await run(()=>scenarioTrial(current().scenarios[1]).getCell(0,4,2).text),'172');
  await run(()=>loadBook(JSON.parse(serializeBook())));assert.deepEqual(await values(),baseline);
  await assert.rejects(run(()=>tableTrial({range:[0,0,1,2],row:'',column:'D2'})),/formula|Clear/);
  await assert.rejects(run(()=>tableTrial({range:[0,0,1,2],row:'A1',column:''})),/outside/);
  await assert.rejects(run(()=>scenarioAddresses('A1:A33')),/32/);
  await assert.rejects(run(()=>saveScenario({name:'Alpha',inputs:[{address:'B2',value:'=1+1'}]})),/constant/);
  await assert.rejects(run(()=>saveScenario({name:'Usual',inputs:[{address:'B1',value:'31'}]})),/unique/);
  await run(()=>{
    const s=sheet('Single input',[['4','=A1+1','','','=B1','=1/A1'],['','','','0'],['','','','3']]);
    loadBook({name:'Trials',index:0,sheets:[s]});
    saveDataTable({range:[3,0,5,2],row:'',column:'A1'});
  });
  assert.deepEqual(await run(()=>[numberAt(4,1),valueAt(5,1),numberAt(4,2),raw(0,0)]),[1,'#DIV/0!',4,'4']);
  await run(()=>{const s=current();saveScenario({name:'Text',inputs:[{address:'A1',value:scenarioLiteral('=99')}]});
    showScenario(s.scenarios[0])});
  assert.equal(await run(()=>valueAt(0,0)),'=99');
});
