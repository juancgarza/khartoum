'use strict';
const fs=require('node:fs');
const ExcelJS=require('exceljs');
const {zipSync,unzipSync,strFromU8,strToU8}=require('fflate');
require('./harness.cjs')('Advanced criteria, extracted columns, unique records and saved filter visibility',
async({p,run,go,assert,press,menu,click,openFile,exportFile})=>{
  const shot=async key=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-advanced-'+key+'.png'})};
  const input=name=>p.getByLabel(name,{exact:true});
  const totals=()=>run(()=>[valueAt(4,0),valueAt(4,1),[...model.filteredRows[0]],current().hiddenRows]);
  const load=()=>run(()=>{
    const s=sheet('Orders',[
      ['Stable','Sales','Cost','Order','=SUBTOTAL(9,B2:B6)','Sales','Sales','Margin'],
      ['Pine','40','36',"'001",'=SUBTOTAL(109,B2:B6)','>=20','<60','=B2>C2'],
      ['pine','15','16',"'002",'','60'],
      ['Hill','24','15',"'003"],['Hills','60','40',"'=1+2"],['Hill','24','15',"'003"]
    ]);
    s.hiddenRows=[1,5];s.styles.B4=s.styles.B6={format:'number',decimals:2};
    loadBook({name:'Filter',sheets:[s,sheet('Tests',[['Above average'],['=Orders!B2>AVERAGE(Orders!$B$2:$B$6)']])],
      names:[{name:'Database',formula:'Orders!$A$1:$D$6'},{name:'Criteria',formula:'Orders!$F$1:$H$3'}],index:0});
  });
  await load();
  assert.deepEqual(await totals(),['163','99',[],[1,5]]);
  assert.deepEqual(await run(()=>advancedMatches({list:'Database',criteria:'Tests!A1:A2'}).rows),[1,4]);
  assert.deepEqual(await run(()=>advancedMatches({list:'A1:D6',criteria:'F1:H3'}).rows),[1,3,4,5]);
  await menu('Data','Advanced filter…');
  assert.equal(await input('List range').inputValue(),'Database');
  assert.equal(await input('Criteria range').inputValue(),'Criteria');
  await input('Unique records only').check();
  await p.getByRole('button',{name:'Preview',exact:true}).click();await shot('preview');
  assert.match(await p.locator('.advanced-panel .analysis-size').textContent(),/3 of 5/);
  await p.locator('.advanced-panel .primary').click();
  assert.deepEqual(await totals(),['124','84',[2,5],[1,5]]);
  await run(()=>{
    const copy=duplicateTableSheet(current(),'Second look');
    validateAdvanced(copy);
    if(!copy.advanced.criteria.includes('Second look'))throw Error('Filter still points to source sheet.');
  });
  await run(()=>change(()=>set(5,1,'>=30')));
  assert.deepEqual(await totals(),['124','84',[2,5],[1,5]]);
  await menu('Data','Reapply filters');
  assert.deepEqual(await totals(),['100','60',[2,3,5],[1,5]]);
  await press('Control+z');
  assert.deepEqual(await totals(),['124','84',[2,5],[1,5]]);
  await run(()=>loadBook(decodeBook(JSON.parse(serializeBook()))));
  assert.deepEqual(await totals(),['124','84',[2,5],[1,5]]);
  const saved=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Advanced.xlsx',saved);
  const files=unzipSync(saved),xml=strFromU8(files['xl/workbook.xml']);
  assert.match(xml,/_xlnm\._FilterDatabase/);assert.match(xml,/_xlnm\.Criteria/);
  const check=new ExcelJS.Workbook();await check.xlsx.load(saved);
  assert.deepEqual([1,2,3,4,5,6].map(n=>!!check.worksheets[0].getRow(n).hidden),[false,true,true,false,false,true]);
  await openFile('Advanced.xlsx',saved);await p.waitForFunction(()=>book.name==='Advanced');
  assert.deepEqual(await totals(),['124','84',[2,5],[1,5]]);
  await menu('Data','Reapply filters');
  assert.deepEqual(await totals(),['100','60',[2,3,5],[1,5]]);
  await menu('Data','Clear filters (1)');
  assert.deepEqual(await totals(),['163','99',[],[1,5]]);
  await run(()=>change(()=>{set(10,0,'Order');set(11,0,'Stable');set(10,1,'Existing')}));
  await go('A1:D6');await menu('Data','Advanced filter…');
  await input('Action').selectOption('copy');
  await input('Criteria range').fill('');
  await input('Copy to').fill('K1:L1');
  await input('Unique records only').check();
  await p.getByRole('button',{name:'Preview',exact:true}).click();
  assert.match(await p.locator('.advanced-panel .analysis-size').textContent(),/4 of 5/);
  await p.locator('.advanced-panel .primary').click();
  assert.match(await p.locator('.advanced-panel .problem').textContent(),/K2 contains data/);
  assert.equal(await run(()=>valueAt(10,1)),'Existing');
  await input('Replace existing output cells').check();
  await shot('copy');
  await p.locator('.advanced-panel .primary').click();
  assert.deepEqual(await run(()=>[1,2,3,4].map(y=>[valueAt(10,y),valueAt(11,y)])),
    [['001','Pine'],['002','pine'],['003','Hill'],['=1+2','Hills']]);
  assert.equal(await run(()=>model.getCellType(0,5,11)),2);
  await run(()=>{
    const next=fromExcel(excelBytes(),'Copy');
    if(!next.sheets[0].advanced.extract)throw Error('No extract headers.');
  });
  await press('Control+z');
  assert.equal(await run(()=>valueAt(10,1)),'Existing');
  await assert.rejects(run(()=>advancedMatches({list:'A1:D6',copyTo:'D4'})),/destination|separate|headings/);
  await assert.rejects(run(()=>advancedMatches({list:'A1:D6',criteria:'A2:B3'})),/separate/);
  await assert.rejects(run(()=>advancedMatches({list:'A1:C6',criteria:'K1:K2'})),/heading/);
  await run(()=>{
    const next=sheet('To'),from=sheet('From',[['A','B'],['001','2'],['001','3']]);
    loadBook({name:'Across',index:0,sheets:[next,from]});
    applyAdvanced(advancedMatches({list:'From!A1:B3',copyTo:'B1'}));
  });
  assert.deepEqual(await run(()=>[valueAt(1,0),valueAt(2,2)]),['A','3']);

  // Excel uses built-in names for database inputs. A local advanced
  // filter can shadow the global criteria without affecting other tabs.
  const source=new ExcelJS.Workbook(),orders=source.addWorksheet('Orders'),review=source.addWorksheet('Review');
  orders.addRows([['Group','Amount',null,'Group'],['East',15,null,'East'],['West',30],['East',null]]);
  review.addRows([['Group'],['West']]);
  for(const s of [orders,review]){
    s.getCell('F1').value={formula:'DSUM(Database,"Amount",Criteria)',result:9999};
    s.getCell('F2').value={formula:'DGET(_xlnm.Database,"Amount",_xlnm.Criteria)',result:9999};
    s.getCell('F4').value={formula:'"_xlnm.Criteria"',result:'_xlnm.Criteria'};
    s.getCell('F3').value={formula:'DCOUNT(Database,,Criteria)',result:9999};
  }
  const parts=unzipSync(new Uint8Array(await source.xlsx.writeBuffer()));
  parts['xl/workbook.xml']=strToU8(strFromU8(parts['xl/workbook.xml']).replace(/<calcPr/, [
    '<definedNames>',
    '<definedName name="_xlnm.database" comment="Sales ledger">Orders!$A$1:$B$4</definedName>',
    '<definedName name="_xlnm.Criteria">Orders!$D$1:$D$2</definedName>',
    '<definedName name="_xlnm.Criteria" localSheetId="1">Review!$A$1:$A$2</definedName>',
    '</definedNames><calcPr'
  ].join('')));
  await openFile('Builtin.xlsx',Buffer.from(zipSync(parts)));
  await p.waitForFunction(()=>book.name==='Builtin');
  const answers=()=>run(()=>[0,1].map(i=>[1,2,3].map(y=>model.getCell(i,y,6)?.text)));
  assert.deepEqual(await answers(),[['15','15','2'],['30','30','1']]);
  await run(()=>change(()=>set(1,1,'21')));
  assert.deepEqual(await answers(),[['21','21','2'],['30','30','1']]);
  if(await p.locator('dialog[open]').count())await press('Escape');
  const builtins=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Database.xlsx',builtins);
  const definitions=strFromU8(unzipSync(builtins)['xl/workbook.xml']);
  assert.equal((definitions.match(/name="_xlnm\.database"/gi)||[]).length,1);
  assert.equal((definitions.match(/name="_xlnm\.criteria"/gi)||[]).length,2);
  assert.doesNotMatch(definitions,/name="(?:database|criteria)"/i);
  assert.match(definitions,/Sales ledger/);
  const cells=strFromU8(unzipSync(builtins)['xl/worksheets/sheet2.xml']);
  assert.match(cells,/DGET\(_xlnm\.database,.*_xlnm\.Criteria\)/i);
  assert.match(cells,/&quot;_xlnm\.Criteria&quot;|"_xlnm\.Criteria"/);
  await openFile('Database.xlsx',builtins);
  await p.waitForFunction(()=>book.name==='Database');
  assert.deepEqual(await answers(),[['21','21','2'],['30','30','1']]);
  await run(()=>loadBook(decodeBook(JSON.parse(serializeBook()))));
  assert.deepEqual(await answers(),[['21','21','2'],['30','30','1']]);
});
