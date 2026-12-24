// The JS suite uses ExcelJS as a separate writer and reader. The optional
// openpyxl test adds an independent Python path with inline strings.
const fs=require('node:fs'),os=require('node:os'),path=require('node:path'),{execFileSync}=require('node:child_process');
const ExcelJS=require('exceljs');
require('./harness.cjs')('ExcelJS interoperability',async({p,assert,run,openFile,exportFile})=>{
  const workbook=new ExcelJS.Workbook();
  const a=workbook.addWorksheet('Revenue',{views:[{state:'frozen',xSplit:1,ySplit:1}]});
  const b=workbook.addWorksheet('Sales data');
  b.addRows([['Units','Tax'],[12,.05]]);
  a.addRows([['Branch','Cost','Quantity','Total'],['00121',12.75,{formula:"'Sales data'!A2",result:12},{formula:'B2*C2',result:153}]]);
  a.getCell('B2').numFmt='"$"#,##0.00';
  a.getCell('A2').note='Review account details';
  a.getCell('B2').font={bold:true,name:'Georgia',size:16,italic:true};
  a.getCell('B2').border={bottom:{style:'medium',color:{argb:'FF198674'}}};
  a.getCell('B2').dataValidation={type:'decimal',operator:'greaterThan',formulae:[0]};
  a.getCell('G2').dataValidation={type:'list',formulae:['"10000,1000"']};
  a.getCell('H2').dataValidation={type:'list',formulae:['"TRUE,FALSE"']};
  a.getCell('I2').dataValidation={type:'list',formulae:['"Say ""yes"",no"']};
  a.getCell('F2').value={text:'Details',hyperlink:'https://example.com/sales?year=2026&month=1'};
  a.getCell('A3').value='=9+1';
  a.getCell('B3').value='007';
  a.getCell('C3').value='@SUM(A1...A2)';
  a.getCell('D3').value='Fish & chips <tag>';
  a.getColumn(2).width=31;
  a.mergeCells('A5:D5');a.getCell('A5').value='Renewal';
  a.getCell('M30000').value={formula:'D2*10',result:1530};
  await openFile('Revenue report.xlsx',Buffer.from(await workbook.xlsx.writeBuffer()));
  await p.waitForFunction(()=>book.name==='Revenue report');
  assert.deepEqual(await run(()=>[valueAt(0,1),valueAt(0,2),valueAt(1,2),valueAt(2,2),valueAt(12,29999),current().notes?.A2]),['00121','=9+1','007','@SUM(A1...A2)','1530','Review account details']);
  assert.equal(await p.textContent('#cell-B2'),'$12.75');
  await run(()=>{writeCells(()=>set(1,1,'13.25'));select(5,4);writeCells(()=>set(5,4,'=SEQUENCE(3)'))});
  const saved=await exportFile('Excel workbook (.xlsx)');
  const rebuilt=new ExcelJS.Workbook();
  await rebuilt.xlsx.load(saved);
  const tab=rebuilt.worksheets[0];
  assert.equal(tab.getCell('B2').font.name,'Georgia');
  assert.equal(tab.getCell('B2').border.bottom.style,'medium');
  assert.equal(tab.getCell('B2').dataValidation.operator,'greaterThan');
  assert.deepEqual(tab.getCell('G2').dataValidation.formulae,['"10000,1000"']);
  assert.deepEqual(tab.getCell('H2').dataValidation.formulae,['"TRUE,FALSE"']);
  assert.deepEqual(tab.getCell('I2').dataValidation.formulae,['"Say ""yes"",no"']);
  assert.equal(tab.getCell('C3').value,'@SUM(A1...A2)');
  assert.equal(tab.getCell('D3').value,'Fish & chips <tag>');
  assert.equal(tab.getCell('A3').value,'=9+1');
  assert.equal(tab.getCell('D2').result,159);
  assert.equal(tab.getCell('M30000').result,1590);
  assert.equal(tab.getCell('F2').hyperlink,'https://example.com/sales?year=2026&month=1');
  assert(tab.getCell('D5').isMerged);
  const note=tab.getCell('A2').note;
  assert.equal(typeof note==='string'?note:note.texts.map(r=>r.text).join(''),'Review account details');
  await openFile('Second.xlsx',saved);
  await p.waitForFunction(()=>book.name==='Second');
  await run(()=>writeCells(()=>set(6,1,'1000')));
  assert.equal(await run(()=>valueAt(6,1)),'1000');
  assert.deepEqual(await run(()=>[valueAt(3,1),valueAt(5,6),raw(5,6)]),['159','3','']);
  if(process.env.OPENPYXL){
    const tmp=fs.mkdtempSync(path.join(os.tmpdir(),'kh-openpyxl-'));
    try{
      const filename=path.join(tmp,'fixture.xlsx');
      const fixture=arg=>execFileSync(process.env.PYTHON||'python3',[path.join(__dirname,'excel_fixture.py'),arg,filename],{stdio:'inherit'});
      fixture('make');
      await openFile('Independent.xlsx',fs.readFileSync(filename));
      await p.waitForFunction(()=>book.name==='Independent');
      assert.equal(await run(()=>valueAt(103,11999)),'320.95');
      assert.equal(await p.textContent('#cell-F2'),'2026-06-20');
      assert.equal(await run(()=>current().hiddenCols[0]),9);
      assert.equal(await run(()=>current().notes.F5),'Talk to Sam & Jo <today>');
      assert.equal(await run(()=>current().rules.length),2);
      fs.writeFileSync(filename,await exportFile('Excel workbook (.xlsx)'));
      fixture('verify');
    }finally{fs.rmSync(tmp,{recursive:true,force:true})}
  }
});
