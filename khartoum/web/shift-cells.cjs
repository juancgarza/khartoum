'use strict';
const fs=require('node:fs'),ExcelJS=require('exceljs');
require('./harness.cjs')('Insert and delete cells, reference movement, split rules and partial-array safeguards',
async({p,run,go,press,menu,openFile,exportFile,assert})=>{
  const load=()=>run(()=>{
    const s=sheet('Seats',[
      ['Show','East','West','Total'],
      ['Sun','5','10','=SUM(B2:C2)'],
      ['Mon','4','2','=B3+C3'],
      ['Tue','1','6','=SUM(B4:C4)'],
      ['Sold','=SUM(B2:B4)','=SUM(C2:C4)','=SUM(B2:C4)']
    ]);
    s.styles.B3={bold:true};s.notes={B3:'Late show'};
    s.widths={0:119,1:120,2:121};s.heights={2:39};s.freezeRows=1;
    s.links={C3:{type:'External',target:'https://example.org/'}};
    s.validations=[{kind:'custom',range:[0,1,2,3],predicate:'A2<>""'}];
    s.rules=[{range:[1,1,2,3],rule:{type:'Formula',formula:'B2>3',format:{font:{b:true}}}}];
    const next=sheet('Report',[['=Seats!$B$3','=SUM(Seats!C2:C4)','=Seats!B2','=SUM(Orders)']]);
    loadBook({name:'Show Report',index:0,sheets:[s,next],names:[{name:'Orders',formula:"'Seats'!$B$2:$C$4"}]});
  });
  const dlg=p.locator('dialog.shift-dialog[open]');
  const choose=name=>dlg.getByRole('radio',{name,exact:true}).check();
  const apply=async()=>{
    await dlg.locator('.primary').click();
    assert.equal(await dlg.count(),0,await dlg.count()?await dlg.locator('.problem').textContent():'');
  };
  const sheet=()=>run(()=>current().rows);
  const answers=()=>run(()=>seq(4).map(x=>model.getCell(1,1,x+1).text));
  const snapshot=()=>run(()=>serializeBook());
  const shot=async suffix=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-slide'+suffix+'.png'})};
  await load();
  const before=await snapshot();
  await go('B3:C3');await press('Control+Shift+=');
  await choose('Shift cells down');
  assert.equal(await dlg.locator('.inserted').count(),2);
  assert.equal(await dlg.locator('.shifted').first().textContent(),'4');
  await shot('-down');
  await apply();
  const moved=await sheet();
  assert.equal(moved[2][0],'Mon');assert.equal(moved[2][1],undefined);
  assert.equal(moved[2][3],'=B4+C4');
  assert.equal(moved[3][1],'4');assert.equal(moved[4][3],'=SUM(B2:C5)');
  assert.equal(moved[5][1],'=SUM(B2:B5)');
  assert.deepEqual(await answers(),['4','18','5','28']);
  assert.deepEqual(await run(()=>[current().styles.B4.bold,current().notes.B4,current().links.C4.target,current().heights[2],
    current().freezeRows,book.names[0].formula,book.sheets[1].rows[0][0]]),
    [true,'Late show','https://example.org/',39,1,"'Seats'!$B$2:$C$5",'=Seats!$B$4']);
  assert.deepEqual(await run(()=>current().validations.map(v=>[v.range,v.predicate])),
    [[[0,1,0,3],'A2<>""'],[[1,1,2,4],'B2<>""']]);
  await press('Control+z');assert.equal(await snapshot(),before);
  await press('Control+y');assert.equal((await sheet())[3][1],'4');
  await go('B3:C3');await press('Control+-');await choose('Shift cells up');await apply();
  assert.equal((await sheet())[2][3],'=B3+C3');
  assert.deepEqual(await answers(),['4','18','5','28']);
  await go('B3');await menu('Insert','Insert cells…');
  await choose('Shift cells right');await shot('-right');await apply();
  const pasted=await sheet();
  assert.equal(pasted[2][4],'=C3+D3');assert.equal(pasted[2][3],'2');assert.equal(pasted[2][2],'4');
  assert.equal(pasted[4][1],'=SUM(B2:B4)');
  assert.equal(await run(()=>valueAt(1,4)),'6');
  assert.equal(await run(()=>current().notes.C3),'Late show');
  assert.equal(await run(()=>current().widths[1]),120);
  assert.deepEqual(await answers(),['4','20','5','26']);
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Shifted.xlsx',file);
  const check=new ExcelJS.Workbook();await check.xlsx.load(file);
  assert.equal(check.getWorksheet('Report').getCell('A1').formula,'Seats!$C$3');
  await openFile('Reopened.xlsx',file);await p.waitForFunction(()=>book.name==='Reopened');
  assert.deepEqual(await answers(),['4','20','5','26']);
  await go('C3');await press('Control+-');await choose('Shift cells left');await apply();
  assert.equal(await run(()=>book.sheets[1].rows[0][0]),'=#REF!');
  assert.equal((await answers())[0],'#REF!');
  assert.equal(await run(()=>raw(2,2)),'2');
  await load();await go('B2:C2');await press('Control+-');
  await choose('Entire row');await apply();
  assert.equal((await sheet())[1][0],'Mon');
  assert.equal((await answers())[2],'#REF!');
  await press('Control+z');await go('C3');await press('Control+Shift+=');
  await choose('Entire column');await apply();assert.equal((await sheet())[0][3],'West');
  await run(()=>{
    const s=sheet('Arrays',[['Start','Area','Other'],['Note','={1,2;3,4}'],[],['End']]);
    s.arrayTargets={B2:[2,2]};s.merges=[[1,4,2,4]];
    loadBook({name:'Boundaries',index:0,sheets:[s]});
  });
  const reject=async(addr,choice,message)=>{
    await go(addr);const prior=await snapshot();
    await press('Control+Shift+=');await choose(choice);await dlg.locator('.primary').click();
    assert.match(await dlg.locator('.problem').textContent(),message);
    await press('Escape');assert.equal(await snapshot(),prior);
  };
  await reject('B1','Shift cells down',/split an array/);
  await reject('B5','Shift cells down',/merged cell/);
  await go('B1:C1');await press('Control+Shift+=');await choose('Shift cells down');await apply();
  assert.deepEqual(await run(()=>[current().arrayTargets.B3,current().merges,valueAt(2,3)]),[[2,2],[[1,5,2,5]],'4']);
  await press('Control+z');
  await run(()=>writeCells(()=>set(16383,6,'last')));
  await reject('XFD7','Shift cells right',/outside the worksheet/);
  await load();await go('A1:C4');await menu('Insert','Table…');await p.click('.table-panel .primary');
  await reject('B3','Shift cells down',/split a table/);
  await go('D2');await press('Control+Shift+=');await choose('Shift cells down');await apply();
  assert.deepEqual(await run(()=>current().tables[0].range),[0,0,2,3]);
  await p.setViewportSize({width:375,height:720});
  await go('A2:C2');await press('Control+-');await choose('Shift cells up');
  assert(await dlg.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await shot('-phone');await press('Escape');
});
