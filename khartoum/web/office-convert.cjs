'use strict';
const fs=require('node:fs');
const ExcelJS=require('exceljs');
const X=require('xlsx');
const {zipSync,unzipSync,strToU8}=require('fflate');
function sample(kind){
  const s=X.utils.aoa_to_sheet([
    ['Stand','Price','Quantity','Total'],
    ['Seats',12,30,360],['0010',3,7,'=5+4'],['Écurie',null,null,'東京']
  ]);
  s.D2.f='B2*C2';
  if(['ods','fods','xlml'].includes(kind))s.D2.v=-8;
  s.B2.z='"$"#,##0.00';s['!merges']=[X.utils.decode_range('A4:C4')];
  const b=X.utils.book_new();
  X.utils.book_append_sheet(b,s,'Sales');
  X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([['Review']]),'Archive');
  X.utils.book_set_sheet_visibility(b,1,X.utils.consts.SHEET_HIDDEN);
  return X.write(b,{bookType:kind,type:'buffer'});
}
require('./harness.cjs')('Offline XLS, XLSB, XLT, SpreadsheetML, ODS, OTS and FODS conversions, cancel and file validation',
async({p,run,openFile,exportFile,go,press,assert})=>{
  const requests=[];p.on('request',r=>{if(/^https?:/.test(r.url()))requests.push(r.url())});
  await p.context().setOffline(true);
  const required=[
    ['biff8','xls'],['xlsb','xlsb'],['biff8','xlt'],['xlml','xml'],['ods','ods'],['ods','ots'],['fods','fods']
  ];
  for(const [kind,ext] of required){
    const file='Sample-'+ext;
    await openFile(file+'.'+ext,sample(kind));
    await p.waitForFunction(f=>book.name===f,file+(['xlt','ots'].includes(ext)?' 1':''));
    const result=await run(()=>({
      names:book.sheets.map(s=>s.name),hidden:book.sheets[1].hidden,values:[[0,2],[3,2],[3,1],[0,3],[3,3]].map(([x,y])=>valueAt(x,y)),
      formula:raw(3,1),merge:current().merges?.[0],kind:book.importKind,native:typeof window.XLSX==='undefined'
    }));
    assert(result.native);
    assert.equal(result.kind,ext);
    assert.deepEqual(result.names,['Sales','Archive']);
    assert.deepEqual(result.values,['0010','=5+4','360','Écurie','東京'],kind);
    if(['xlsb','biff8'].includes(kind)){
      // These synthetic binary fixtures contain values only. Actual BIFF
      // formulas are covered by benchmarks/real/office-examples.cjs.
      assert.equal(result.hidden,'hidden');assert.deepEqual(result.merge,[0,3,2,3]);
    }else{
      assert.equal(result.formula,'=B2*C2');
      await go('B2');await p.keyboard.type('18');await press('Enter');
      assert.equal(await run(()=>valueAt(3,1)),'540');
    }
  }
  const saved=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Converted.xlsx',saved);
  const wb=new ExcelJS.Workbook();await wb.xlsx.load(saved);
  assert.equal(wb.worksheets.length,2);
  const cell=a=>wb.worksheets[0].getCell(a).value;
  assert.equal(cell('D2').formula,'B2*C2');assert.equal(cell('D2').result,540);
  assert.equal(cell('D3'),'=5+4');assert.equal(cell('A3'),'0010');
  // BIFF Country. Excel interface in US English, system region set to UK.
  const british=sample('biff8'),country=british.indexOf(Buffer.from('8c00040001000100','hex'));
  assert(country>0);british.writeUInt16LE(44,country+6);
  await openFile('GBP.xls',british);await p.waitForFunction(()=>book.name==='GBP');
  assert.deepEqual(await run(()=>[book.region,book.dateOrder,book.calendarLanguage]),['en-GB','DMY','en']);
  await go('D2');await p.keyboard.type('=DOLLAR(B2)');await press('Enter');
  assert.equal(await run(()=>valueAt(3,1)),'£12.00');
  const regional=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Region.xlsx',regional);
  await openFile('Region.xlsx',regional);await p.waitForFunction(()=>book.name==='Region');
  assert.deepEqual(await run(()=>[book.region,book.dateOrder,valueAt(3,1)]),['en-GB','DMY','£12.00']);
  await go('D3');await p.keyboard.type('=VALUE(D2)+3');await press('Enter');
  assert.equal(await run(()=>valueAt(3,2)),'15');
  const encoded=sample('xlsb').toString('base64');
  const before=await run(()=>serializeBook());
  const stopped=await run(async encoded=>{
    const controller=new AbortController();
    const result=openOfficeFile('Cancel.xlsb',fromBase64(encoded),controller.signal);
    controller.abort();
    try{await result;return false}catch(e){return e.message}
  },encoded);
  assert.equal(stopped,'Conversion canceled.');
  await openFile('Wrong.xlsb',Buffer.from('this is a CSV,not a workbook'));
  await p.waitForFunction(()=>/binary Excel workbook/.test($('toast').textContent));
  await openFile('Wrong.xls',saved);
  await p.waitForFunction(()=>/Excel binary workbook/.test($('toast').textContent));
  await openFile('Wrong.xml',Buffer.from('<html><table><tr><td>42</td></tr></table></html>'));
  await p.waitForFunction(()=>/Excel 2003 XML/.test($('toast').textContent));
  const other=unzipSync(sample('ods'));
  other.mimetype=strToU8('application/vnd.oasis.opendocument.text');
  await openFile('Wrong.ods',Buffer.from(zipSync(other)));
  await p.waitForFunction(()=>/Choose an OpenDocument spreadsheet/.test($('toast').textContent));
  delete other.mimetype;
  other['content.xml']=strToU8('<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><office:body><office:text/></office:body></office:document-content>');
  await openFile('NoSheet.ods',Buffer.from(zipSync(other)));
  await p.waitForFunction(()=>/unencrypted OpenDocument spreadsheet/.test($('toast').textContent));
  assert.equal(await run(()=>serializeBook()),before);
  assert.deepEqual(requests,[]);
});
