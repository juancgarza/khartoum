'use strict';
const test=require('./harness.cjs');
const fs=require('node:fs'),path=require('node:path'),os=require('node:os'),{execFileSync}=require('node:child_process');
test('Cell and sheet protection, inputs, formulas and workbook structure',async({p,run,go,press,assert,menu,click})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  await run(()=>{
    const s=sheet('Gate',[['Entry price','25'],['Seats','120'],['Sales','=B1*B2'],['Deposit','=B3/4'],
      ['Locked?','=CELL("protect",B1)'],['Hidden formula','=FORMULATEXT(B3)'],['Width','=CELL("width",B1)'],
      ['Format','=CELL("format",B1)']]);
    s.widths={0:192,1:162};s.styles.B1={numFmt:'$#,##0.00;[Red]($#,##0.00)'};
    loadBook({name:'Gate',sheets:[s,sheet('Check',[['=Gate!B3','=FORMULATEXT(Gate!B3)']])],index:0});
  });
  const cells=()=>run(()=>[valueAt(1,2),valueAt(1,4),valueAt(1,5),valueAt(1,6),valueAt(2,6),valueAt(1,7),model.getCell(1,1,2).text]);
  assert.deepEqual(await cells(),['3000','1','=B1*B2','18','FALSE','C2-','=B1*B2']);
  await go('B1:B2');await menu('Format','Cell protection…');
  await p.getByLabel('Locked',{exact:true}).uncheck();await click('Apply');
  assert.equal((await cells())[1],'0');
  await go('B3');await menu('Format','Cell protection…');await p.getByLabel('Hide formula',{exact:true}).check();await click('Apply');
  await menu('Format','Protect sheet…');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-protect.png'});
  await p.getByRole('dialog',{name:'Protect sheet'}).getByRole('button',{name:'Protect',exact:true}).click();
  assert.deepEqual(await cells(),['3000','0','#N/A','18','FALSE','C2-','#N/A']);
  assert.equal(await p.inputValue('#formula'),'');
  assert(await p.locator('#formula').evaluate(el=>el.readOnly));
  await press('F2');assert(!await p.isVisible('#editor'));assert.match(await p.textContent('#toast'),/locked/);
  await press('Control+Backquote');assert.equal(await p.locator('#cell-B3').textContent(),'3000');
  assert.equal(await p.locator('#cell-B4').textContent(),'=B3/4');await press('Control+Backquote');
  assert.equal(await run(()=>captureRange().cells[0][0].v),'3000');
  await menu('View','Inspect cell…');assert.doesNotMatch(await p.locator('dialog[open]').innerText(),/B1\*B2/);await press('Escape');
  await go('B1');await p.keyboard.type('30');await press('Tab');assert.equal(await p.inputValue('#address'),'B2');
  await p.keyboard.type('200');await press('Tab');assert.equal(await p.inputValue('#address'),'B1');
  assert.equal((await cells())[0],'6000');
  await run(()=>attempt(()=>pasteExternal('1\n2\n3')));
  assert.match(await p.textContent('#toast'),/B3.*locked/);assert.equal((await cells())[0],'6000');
  const rejected=await run(()=>{
    const results=[];
    for(const f of [
      ()=>change(()=>put(current(),1,2,'x')),
      ()=>shiftGrid('row',true),
      ()=>change(()=>current().styles.B1.locked=true),
      ()=>stageMacro('SET B1 111\nSET B3 0'),
      ()=>applyMacro('STYLE B3 bold'),
      ()=>format({bold:true}),
      ()=>change(()=>delete current().protection),
      ()=>writeCells(()=>{set(1,0,'1');set(1,2,'0')})
    ]){try{f();results.push('')}catch(e){results.push(e.message)}}
    return results;
  });
  for(const message of rejected)assert.match(message,/protect|locked/i);
  await run(()=>applyMacro('SET B1 32'));assert.equal((await cells())[0],'6400');
  await menu('Format','Protect workbook structure…');await click('Protect');
  await run(()=>attempt(()=>add(sheet('More'))));
  assert.match(await p.textContent('#toast'),/structure is protected/);assert.equal(await run(()=>book.sheets.length),2);
  const data=await run(()=>toBase64(excelBytes()));
  const dir=fs.mkdtempSync(path.join(os.tmpdir(),'kh-protect-'));
  try{
    const file=process.env.PROTECTED_XLSX||path.join(dir,'locked.xlsx');
    fs.writeFileSync(file,Buffer.from(data,'base64'));
    if(process.env.OPENPYXL)execFileSync('python3',['-c',[
      'from openpyxl import load_workbook','import sys','w=load_workbook(sys.argv[1])','s=w.active',
      'assert s.protection.sheet and s.protection.formatCells and w.security.lockStructure',
      'assert s["B3"].protection.hidden and s["B3"].protection.locked',
      'assert not s["B1"].protection.locked and not s["B2"].protection.locked',
      'assert s["B3"].value=="=B1*B2"'
    ].join('\n'),file]);
  }finally{fs.rmSync(dir,{force:true,recursive:true})}
  await run(encoded=>loadBook(fromExcel(fromBase64(encoded),'Prices')),data);
  assert.equal(await run(()=>sheetProtected(current())),true);
  assert.deepEqual(await cells(),['6400','0','#N/A','18','FALSE','C2-','#N/A']);
  await go('B3');assert.equal(await p.inputValue('#formula'),'');
  await menu('Format','Unprotect sheet');assert.equal(await p.inputValue('#formula'),'=B1*B2');
  await menu('Format','Protected workbook…');await click('Unprotect');
  assert.equal(await run(()=>!!book.structure?.lockStructure),false);
  const flag=await run(()=>{
    const s=sheet('Clinic',[['Test','1'],['=B1']]);
    s.protection={sheet:true,password:'0000',sort:false,autoFilter:false,selectLockedCells:false};
    s.columnStyles={1:{locked:false}};s.styles.B3={locked:true,numFmt:'0.00'};s.rowStyles={1:{locked:true,hideFormula:true}};
    loadBook({name:'Sample',sheets:[s],index:0});
    const v=fromExcel(excelBytes(),'Returned');loadBook(v);
    const t=current(),ok=Object.entries(s.protection).every(([k,v])=>t.protection[k]===v);
    return [ok,protectedPassword(t),editableCell(t,1,0),editableCell(t,1,1),concealedCell(t,0,1),editableCell(t,1,2)];
  });
  assert.deepEqual(flag,[true,true,true,false,true,false]);
  await menu('Format','Protected sheet…');assert.match(await p.locator('dialog[open]').textContent(),/Excel/);
  await press('Escape');assert(await run(()=>sheetProtected(current())));
  // A missing s and an explicit s="0" are distinct under a column default.
  const inherited=await run(()=>{
    const s=sheet('Prices',[['10','20'],['11','21'],['12','22']]);
    s.columnStyles={1:{locked:false,numFmt:'0.00'}};
    s.rowStyles={2:{locked:false,hideFormula:true}};
    s.protection={sheet:true,formatCells:false};
    loadBook({name:'Defaults',index:0,sheets:[s]});
    const path='xl/worksheets/sheet1.xml',files=unpackWorkbook(excelBytes()),xml=xmlPart(files,path);
    const cells=doc=>Object.fromEntries(descendants(doc,'c').map(c=>[attr(c,'r'),c]));
    const source=cells(xml);
    for(const key of ['B1','A3','B3'])source[key].removeAttribute('s');
    source.B2.setAttribute('s','0');savePart(files,path,xml);
    loadBook(fromExcel(Codec.zipSync(files),'Defaults'));
    const status=()=>[editableCell(current(),1,0),editableCell(current(),1,1),
      concealedCell(current(),0,2),concealedCell(current(),1,2)];
    const before=status();
    const saved=excelBytes(),exported=cells(xmlPart(unpackWorkbook(saved),path));
    const present=['B1','B2','A3','B3'].map(key=>exported[key].hasAttribute('s'));
    loadBook(fromExcel(saved,'Restored'));const after=status();
    select(1,0);format({bold:true});
    const changed=excelBytes(),edited=cells(xmlPart(unpackWorkbook(changed),path));
    loadBook(fromExcel(changed,'Override'));
    return {before,after,present,override:edited.B1.hasAttribute('s'),bold:styleAt(1,0).bold,final:status()};
  });
  assert.deepEqual(inherited.before,[true,false,true,true]);
  assert.deepEqual(inherited.present,[false,true,false,false]);
  assert.deepEqual(inherited.before,inherited.after);assert.deepEqual(inherited.before,inherited.final);
  assert(inherited.override&&inherited.bold);
});
