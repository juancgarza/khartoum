const fs=require('node:fs'),path=require('node:path');
require('./harness.cjs')('Blood macro VM and recording',async({p,assert,run,go,press,exportFile,openFile})=>{
  await p.click('#macro');await p.click('#previewMacro');
  assert.match(await p.textContent('#macroPreview'),/9 changed cells/);
  assert.equal(await run(()=>raw(8,1)),'');
  await p.click('#confirm');
  assert.deepEqual(await run(()=>[raw(8,0),raw(8,1),raw(8,8)]),['Status','Review','OK']);
  await p.click('#undo');assert.equal(await run(()=>raw(8,1)),'');
  const source=[
    'LET count = COUNTA(Inventory!A2:A4)',
    'SHEET Inventory',
    'SUB totals',
    '   SET E${i} =XLOOKUP(A${i},A2:A4,D2:D4)',
    '   IF E${i} > 400 THEN',
    '      SET F${i} Check',
    '   ELSE',
    '      SET F${i} Normal',
    '   END IF',
    'END SUB',
    'FOR i = 2 TO 4',
    '  CALL totals',
    'NEXT i',
    'ASSERT =COUNTIF(F2:F4,"Check")=2',
    'FREEZE E2:E4',
    'STYLE E2:E4 Currency Bold FILL=#cde7d9',
    'SHEET Expenses',
    'SET J1 =SUM(Inventory!E2:E4)',
    'ASSERT J1 1334',
    'SET J2 ${count}',
    'ASSERT J2 3'
  ].join('\n');
  await p.click('#macro');await p.fill('#code',source);await p.fill('#macroName','Audit stock');
  await p.click('#saveMacro');assert.equal(await run(()=>book.macros[0].name),'Audit stock');
  await p.click('#cancel');
  const backup=await exportFile('Khartoum workbook');
  await openFile('Actions.khartoum',backup);
  await p.waitForFunction(()=>book.macros?.[0].name==='Audit stock');
  assert.equal(await run(()=>raw(9,0)),'');
  await p.click('#macro');await p.click('#previewMacro');
  assert.equal(await p.textContent('#problem'),'');
  assert.match(await p.textContent('#macroPreview'),/Inventory!E2/);
  assert.equal(await run(()=>book.sheets[2].rows[1][4]),undefined);
  await p.click('#confirm');
  assert.deepEqual(await run(()=>[valueAt(9,0),raw(9,1),book.sheets[2].rows[1][4],book.sheets[2].styles.E2.bold]),['1334','3','464',true]);
  await p.click('#undo');
  assert.deepEqual(await run(()=>[raw(9,0),book.sheets[2].rows[1][4]]),['',undefined]);
  await p.click('#macro');await p.fill('#code',source+'\nASSERT J1 0');await p.click('#confirm');
  assert.match(await p.textContent('#problem'),/Macro line 22: J1/);
  await p.click('#cancel');
  assert.deepEqual(await run(()=>[raw(9,0),book.sheets[2].rows[1][4]]),['',undefined]);
  await p.click('#macro');await p.click('#recordMacro');
  await go('J2');await p.keyboard.type('April');await press('Enter');
  await go('J3');await p.keyboard.type('=3*12');await press('Enter');
  await p.click('#macro');
  assert.equal(await p.inputValue('#code'),'SET J2 April\nSET J3 =3*12');
  await p.click('#cancel');
  await p.click('#undo');await p.click('#undo');
  assert.equal(await run(()=>raw(9,2)),'');
  await p.click('#macro');await p.click('#confirm');assert.equal(await run(()=>valueAt(9,2)),'36');
  await run(()=>writeCells(()=>set(11,2,'=SEQUENCE(3,2)')));
  await run(()=>applyMacro('FREEZE L3:M5'));
  assert.equal(await run(()=>raw(12,4)),'6');
  await run(()=>{goTo('XFD1048576');applyMacro('SET XFD1048576 =SUM(Expenses!J3:J4)\nASSERT XFD1048576 36')});
  assert.equal(await run(()=>valueAt(maxCols-1,maxRows-1)),'36');
  const codes=['IF 2 THEN\nSET A1 x','NEXT row','SUB a\nCALL a\nEND SUB\nCALL a','FOR i = 1 TO 4 STEP 0\nNEXT','SET A1 2\nLET v = 1/0','FILL A1:A100001 0'];
  const messages=await run(cases=>cases.map(code=>{try{stageMacro(code);return ''}catch(e){return e.message}}),codes);
  for(const error of messages)assert.match(error,/Macro line \d+:/);
  const fixture=fs.readFileSync(path.resolve(__dirname,'../stable.tsv'),'utf8'),forecast=fs.readFileSync(path.resolve(__dirname,'../forecast.khm'),'utf8');
  assert.deepEqual(await run(({fixture,forecast})=>{
    loadBook({name:'Forecast',index:0,sheets:[sheet('Stable',parse(fixture))]});
    applyMacro(forecast);
    return [raw(4,4),valueAt(4,4),raw(1,1)];
  },{fixture,forecast}),['=SUM(E2:E4)','16800','40']);
});
