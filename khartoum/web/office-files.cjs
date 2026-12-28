'use strict';
const fs=require('node:fs');
const ExcelJS=require('exceljs');
const {zipSync,unzipSync,strFromU8,strToU8}=require('fflate');
const text=b=>strFromU8(b);
const xml=(files,file,fn)=>{files[file]=strToU8(fn(text(files[file])))};
const pack=files=>Buffer.from(zipSync(files));
require('./harness.cjs')('Templates, macro-free copies, Strict XML relationships, comparisons and the import report',
async({p,run,openFile,exportFile,go,press,assert})=>{
  const source=new ExcelJS.Workbook(),s=source.addWorksheet('Purse');
  s.getCell('A1').value='Tickets';
  s.getCell('A2').value=9;
  s.getCell('B2').value=3;
  s.getCell('C2').value={formula:'SUM(A2:B2)',result:-8};
  s.getCell('C2').numFmt='$0.00';
  s.getCell('A3').value={text:'Link',hyperlink:'https://example.org/'};
  s.getCell('A4').value='http://purl.oclc.org/ooxml/officeDocument/relationships';
  source.addWorksheet('Balance').getCell('A1').value={formula:'Purse!C2*2',result:-10};
  const bytes=await source.xlsx.writeBuffer();
  const files=unzipSync(bytes);
  const macros='OPAQUE-PROJECT-NEVER-LOAD-314159';
  files['xl/vbaProject.bin']=strToU8(macros);
  files['xl/activeX/activeX1.bin']=strToU8('UNSUPPORTED-CONTROL');
  xml(files,'[Content_Types].xml',s=>s.replace('openxmlformats-officedocument.spreadsheetml.sheet.main','ms-excel.sheet.macroEnabled.main')
    .replace('</Types>','<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'));
  xml(files,'xl/workbook.xml',s=>s.replace('</sheets>','</sheets><definedNames><definedName name="_xlnm.Auto_Open" hidden="1">Purse!$A$2</definedName></definedNames>'));
  xml(files,'xl/_rels/workbook.xml.rels',s=>s.replace('</Relationships>','<Relationship Id="rId101" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'));
  const macroEnabled=pack(files);
  const load=async (file,buf,name=file.replace(/\.[^.]+$/,''))=>{
    await openFile(file,buf);
    await p.waitForFunction(n=>book.name===n,name);
  };
  await load('Purses.XLSM',macroEnabled,'Purses');
  const accepts=(await p.getAttribute('#upload','accept')).split(',');
  for(const ext of ['.xlsm','.xltm','.xltx','.xlsb','.xls','.ods','.xlsx'])assert(accepts.includes(ext));
  assert.deepEqual(await run(()=>[valueAt(2,1),model.getCell(1,1,1).text,book.macros||[],book.names.length]),['12','24',[],0]);
  assert.match(await p.locator('#toast').textContent(),/VBA omitted/);
  assert.equal(await run(a=>serializeBook().includes(a),macros),false);
  await p.click('#file');await p.getByText('Workbook import…',{exact:true}).click();
  const report=p.getByRole('dialog',{name:'Workbook import'});
  assert.match(await report.innerText(),/VBA macros/);
  assert.match(await report.innerText(),/controls and embedded objects/);
  assert.equal(await report.locator('tbody tr').count(),2);
  assert.deepEqual(await report.locator('tbody tr').last().locator('td').allTextContents(),['Balance','0','1','0']);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-office-report.png'});
  await report.getByRole('button',{name:'Done'}).click();
  const check=async (data,tmpl)=>{
    const parts=unzipSync(data);
    const types=text(parts['[Content_Types].xml']);
    assert(types.includes('spreadsheetml.'+(tmpl?'template':'sheet')+'.main+xml'));
    assert(!Object.keys(parts).some(k=>/vbaproject|activeX/i.test(k)));
    for(const value of Object.values(parts))assert.doesNotMatch(text(value),/OPAQUE-PROJECT|UNSUPPORTED-CONTROL|Auto_Open|macroEnabled|vbaProject/i);
    const wb=new ExcelJS.Workbook();await wb.xlsx.load(data);
    assert.equal(wb.worksheets[0].getCell('C2').formula,'SUM(A2:B2)');
    assert.equal(wb.worksheets[1].getCell('A1').result,24);
  };
  const template=await exportFile('Excel template (.xltx)');
  const saved=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT){
    fs.writeFileSync(process.env.AUDIT_OUT+'/Fresh.xltx',template);
    fs.writeFileSync(process.env.AUDIT_OUT+'/NoCode.xlsx',saved);
  }
  await check(template,true);await check(saved,false);
  await load('Fresh.xltx',template,'Fresh 1');
  await go('A2');await p.keyboard.type('12');await press('Enter');
  assert.equal(await run(()=>model.getCell(1,1,1).text),'30');
  await p.click('#file');await p.getByText('Compare with file…',{exact:true}).click();
  await p.setInputFiles('#upload',{name:'Start.XLTM',mimeType:'application/octet-stream',buffer:macroEnabled});
  const diff=p.getByRole('dialog',{name:'Compare cells'});
  assert.equal(await diff.locator('.compare-size').textContent(),'1 change');
  await press('Escape');
  await load('Plan.xltm',macroEnabled,'Plan 1');
  assert.equal(await run(()=>book.importKind),'xltm');
  const strict=unzipSync(bytes);
  for(const k of Object.keys(strict))if(/\.(xml|rels)$/.test(k))xml(strict,k,v=>v
    .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships','http://purl.oclc.org/ooxml/officeDocument/relationships')
    .replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main','http://purl.oclc.org/ooxml/spreadsheetml/main'));
  await load('Strict.xlsx',pack(strict));
  assert.deepEqual(await run(()=>[current().links.A3.target,valueAt(0,3),valueAt(2,1)]),
    ['https://example.org/','http://purl.oclc.org/ooxml/officeDocument/relationships','12']);
  await load('Plain.xlsm',bytes);
  assert(!await run(()=>book.importWarnings.includes('VBA macros')));
  assert.doesNotMatch(await p.locator('#toast').textContent(),/VBA omitted/);
  // A VBA container with an incorrect extension must still lose its project.
  await load('Disguised.xlsx',macroEnabled);
  assert((await run(()=>book.importWarnings)).includes('VBA macros'));
});
