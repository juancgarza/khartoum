'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Paste Special, linked cells, formats, arithmetic and partial rule replacement',
async({p,assert,run,go,press,click,menu,exportFile,openFile})=>{
  const load=()=>run(()=>{
    const s=sheet("Q1's cost",[
      ['Count','Factor','Gross','Fees','Total','Future'],
      ['5','2','=A2*3','20','10','100'],
      ['9','','=A3*3','26','12','120'],
      ['6','4','8','18','6','90'],
      ['7','0','14','50','7','240']
    ]);
    s.widths={0:162,1:178,2:138};
    s.styles.B2={format:'percent',decimals:3,bold:true};
    s.styles.C2={format:'currency',decimals:1,bold:true};
    s.styles.E2={italic:true,border:true};
    s.notes={B2:'Share',C2:'Billing'};
    s.validations=[{range:[1,1,1,4],kind:'custom',predicate:'B2<=$A2'},
      {range:[6,0,7,6],kind:'custom',predicate:'G1<50'}];
    s.rules=[
      {range:[1,1,1,4],rule:{type:'Formula',formula:'B2<$A2',format:{fill:{color:'#256a50'}}}},
      {range:[6,0,7,6],rule:{type:'Formula',formula:'G1>7',format:{font:{b:true}}}}
    ];
    loadBook({name:'Clipboard',index:0,sheets:[s,sheet('Budget')]});
  });
  const copy=async addr=>{await go(addr);await press('Control+c')};
  const paste=async (src,to,opts='all')=>{
    await go(src);await run(()=>{captureRange()});await go(to);
    await run(arg=>pasteCells(arg),opts);
  };
  const read=(x,y,n=1)=>run(({x,y,n})=>seq(n).map(i=>raw(x,y+i)),{x,y,n});
  const panel=p.locator('.paste-dialog'),pick=name=>panel.getByLabel(name,{exact:true});
  await load();
  await copy('B2:B4');await go('C2:C4');await press('Control+Alt+v');
  await pick('Values').check();
  await pick('Operation').selectOption('multiply');
  await pick('Skip blanks').check();
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-paste.png'});
  await p.setViewportSize({width:390,height:844});
  assert.ok(await panel.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-paste-mobile.png'});
  await p.setViewportSize({width:1320,height:884});
  await panel.locator('button.primary').click();
  assert.deepEqual(await read(2,1,3),['=(A2*3)*(2)','=A3*3','32']);
  await run(()=>writeCells(()=>set(0,1,'10')));
  assert.equal(await run(()=>valueAt(2,1)),'60');
  await press('Control+z');await press('Control+z');
  assert.deepEqual(await read(2,1,3),['=A2*3','=A3*3','8']);
  await paste('B2','D2,D4:D5',{mode:'values',operation:'divide'});
  assert.deepEqual(await read(3,1,4),['10','26','9','25']);
  await paste('B2','D2,D5',{mode:'values',operation:'subtract'});
  assert.deepEqual(await read(3,1,4),['8','26','9','23']);
  await paste('B5','D5',{mode:'values',operation:'divide'});
  assert.equal(await run(()=>valueAt(3,4)),'#DIV/0!');
  await paste('C2','D2',{mode:'formulas',operation:'add'});
  assert.deepEqual(await read(3,1),['=(8)+(B2*3)']);
  assert.equal(await run(()=>valueAt(3,1)),'14');
  await paste('C2','E2','formulasNumbers');
  assert.deepEqual(await run(()=>[raw(4,1),styleAt(4,1)]),['=C2*3',{italic:true,border:true,format:'currency',decimals:1}]);
  await paste('B2','E2','valuesNumbers');
  assert.deepEqual(await run(()=>[raw(4,1),styleAt(4,1)]),['2',{italic:true,border:true,format:'percent',decimals:3}]);
  await paste('B2','E2','exceptBorders');
  assert.deepEqual(await run(()=>[styleAt(4,1).bold,styleAt(4,1).border,styleAt(4,1).italic??false]),[true,true,false]);
  await load();
  await copy('B2:C2');await go('D2');await menu('Edit','Paste special…');await click('More options…');
  await pick('Comments and notes').check();await pick('Transpose').check();await panel.locator('.primary').click();
  assert.deepEqual(await run(()=>[raw(3,1),raw(3,2),current().notes.D2,current().notes.D3]),['20','26','Share','Billing']);
  await paste('B2:C4','D2','widths');
  assert.deepEqual(await run(()=>[current().widths[3],current().widths[4],raw(3,1)]),[178,138,'20']);
  await paste('B2:C2','I2:J2,I5:J5','values');
  assert.deepEqual(await run(()=>[raw(8,1),raw(9,1),raw(8,4),raw(9,4)]),['2','15','2','15']);
  await paste('B2:B3','G2:G3,G5:G6','validation');
  const checks=()=>run(()=>[0,1,2,3,4,5,6].map(y=>{
    const item=validationAt(6,y);return validationFormula(item,item.predicate,6,y);
  }));
  assert.deepEqual(await checks(),['G1<50','G2<=$A2','G3<=$A3','G4<50','G5<=$A5','G6<=$A6','G7<50']);
  await assert.rejects(run(()=>writeCells(()=>{set(6,1,'4');set(6,2,'100')})),/Invalid value/);
  assert.deepEqual(await read(6,1,2),['','']);
  await paste('B2:B3','G2:G3,G5:G6','formats');
  const formatting=()=>run(()=>[0,1,2,3,4,5,6].map(y=>current().rules.filter(r=>conditionalContains(r,6,y))
    .map(r=>validationFormula(r,r.rule.formula,6,y)).join('|')));
  assert.deepEqual(await formatting(),['G1>7','G2<$A2','G3<$A3','G4>7','G5<$A5','G6<$A6','G7>7']);
  await paste('B2','G4','merge');
  assert.equal((await formatting())[3],'G4>7|G4<$A4');
  await copy('B2:C2');await press('Control+PageDown');await go('A1');
  await menu('Edit','Paste special…');await click('Paste link');
  assert.deepEqual(await run(()=>[raw(0,0),raw(1,0),valueAt(1,0)]),["='Q1''s cost'!$B$2","='Q1''s cost'!$C$2",'15']);
  await press('Control+PageUp');await run(()=>writeCells(()=>set(0,1,'8')));
  assert.equal(await run(()=>model.getCell(1,1,2).text),'24');
  const rules=await checks(),styles=await formatting();
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Paste.xlsx',bytes);
  await openFile('Clipboard again.xlsx',bytes);await p.waitForFunction(()=>book.name==='Clipboard again');
  assert.deepEqual(await checks(),rules);
  assert.deepEqual(await formatting(),styles);
  assert.equal(await run(()=>model.getCell(1,1,2).text),'24');
  await load();
  await run(()=>writeCells(()=>set(10,1,'=SEQUENCE(3)')));
  await paste('K3','M3');
  assert.deepEqual(await read(12,2),['2']);
  await assert.rejects(paste('B2:C2','J3'),/first cell/);
  assert.deepEqual(await read(9,2),['']);
  await run(()=>{current().protection={sheet:true};current().styles.D2={locked:false}});
  await assert.rejects(paste('B2:C2','D2'),/locked/);
  assert.deepEqual(await read(3,1),['20']);
  await assert.rejects(paste('B2','D2','validation'),/Unprotect/);
  await assert.rejects(paste('B2','D2','widths'),/protected/);
});
