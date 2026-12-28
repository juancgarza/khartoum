'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const vm=require('node:vm'),path=require('node:path');
const web=require('node:module').createRequire(path.resolve(__dirname,'../../../khartoum/web/package.json'));
const {scanner,workbook}=require('./scanner.cjs');
const code=scanner()+workbook();
const {DOMParser}=web('@xmldom/xmldom');
const {strToU8,zipSync}=web('fflate');
const inventory=vm.runInNewContext(code+'\nworksheetFiles.inventory',{DOMParser,performance,TextDecoder,TextEncoder,setTimeout});
const names=new Set(['SUM','ABS','IF','SORT','LET','LAMBDA','FILTER']);
const file=(bytes,name='book.xlsx')=>new File([bytes],name);
const scan=(bytes,name)=>inventory(file(bytes,name),names);
function excel(overrides={}){
  const main='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const sheet=cells=>'<worksheet xmlns="'+main+'"><sheetData><row r="1">'+cells+'</row></sheetData></worksheet>';
  const parts={
    'xl/workbook.xml':'<workbook xmlns="'+main+'" xmlns:r="'+rel+'"><sheets>'+
      '<sheet name="Private report" sheetId="1" r:id="one"/><sheet name="Rates" sheetId="2" r:id="two" state="veryHidden"/>'+
      '<sheet name="Chart" sheetId="3" r:id="chart"/></sheets><definedNames><definedName name="Name">SORT(A1)</definedName></definedNames></workbook>',
    'xl/_rels/workbook.xml.rels':'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
      '<Relationship Id="one" Type="'+rel+'/worksheet" Target="/xl/worksheets/sheet1.xml"/>'+
      '<Relationship Id="two" Type="'+rel+'/worksheet" Target="worksheets/costs.xml"/>'+
      '<Relationship Id="chart" Type="'+rel+'/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>',
    'xl/worksheets/sheet1.xml':sheet('<c r="A1"><f t="shared" ref="A1:B1" si="0">SUM(A9)+SUM(A10)</f><v>8</v></c>'+
      '<c r="B1"><f t="shared" si="0"/><v>SORT(1234)</v></c><c r="C1"><f>ABS(-1)+PrivateClient()</f></c>'+
      '<c r="D1"><f/><v>42</v></c>'),
    'xl/worksheets/costs.xml':sheet('<c r="A1"><f t="array">_xlfn._xlws.FILTER(B2:D4,B2:B4&gt;1)</f></c>'+
      '<c r="B1"><f>IF(B2&gt;3,"SORT(",PrivateClient())</f></c><c r="C1"><f>1+2</f></c>'),
    'xl/worksheets/unused.xml':sheet('<c r="A1"><f>SORT(B1:B3)</f></c>'),
    'xl/vbaProject.bin':'SORT(4)',
    ...overrides
  };
  return zipSync(Object.fromEntries(Object.entries(parts).map(([key,s])=>[key,strToU8(s)])));
}
test('only linked worksheet cell definitions count, including hidden tabs and shared anchors',async()=>{
  for(const suffix of ['xlsx','XLSM']){
    const summary=await scan(excel(),'Private report.'+suffix);
    const {known,...counts}=summary;
    assert.deepEqual(counts,{sheets:2,hidden:1,formulas:5,shared:1,empty:1,withCalls:4,unknown:1});
    assert.deepEqual(Object.fromEntries(known),{SUM:1,ABS:1,FILTER:1,IF:1});
    assert.doesNotMatch(JSON.stringify({...counts,names:[...known]}),/Private|SORT|Costs/i);
  }
});
test('native shorthand, sparse rows, local names and quoted formula text',async()=>{
  const sheet={rows:[null,['@SUM(A1...C1)',null,'+SUM(B1)+SUM(B2)',"'=SORT(1)"],
    ['=LET(local,LAMBDA(a,ABS(a)),local(2))','=1+1','="SUM()"','=@PrivateRate(B2)']]};
  const result=await scan(JSON.stringify({version:2,sheets:[sheet]}),'sample.khartoum');
  assert.deepEqual(Object.fromEntries(result.known),{SUM:2,LET:1,LAMBDA:1,ABS:1});
  assert.deepEqual([result.formulas,result.withCalls,result.unknown],[6,4,1]);
});
test('sparse Khartoum cell triples include the bottom right of the grid and respect replacements',async()=>{
  const data={version:2,sheets:[{cells:[[16383,1048575,'=SUM(A1:A20)'],[1,1,'=SORT(A1:A3)'],[1,1,'12'],
    [0,0,'=SUM(B2:B6)'],[0,0,'=ABS(C5)']]},{hidden:true,cells:[[6,7,'@SUM(A1...B1)']]}]};
  const result=await scan(JSON.stringify(data),'sparse.khartoum');
  assert.deepEqual([result.formulas,result.sheets,result.hidden],[3,2,1]);
  assert.deepEqual(Object.fromEntries(result.known),{SUM:2,ABS:1});
  data.sheets[1].cells.push([16384,1048575,'1']);
  assert.equal((await scan(JSON.stringify(data),'sparse.khartoum')).error,'format');
});
test('failed reads have no workbook content or partial results',async()=>{
  for(const result of [
    await scan(excel({'xl/worksheets/costs.xml':'<worksheet/>'})),
    await scan(excel({'xl/workbook.xml':'<!DOCTYPE workbook><workbook/>'})),
    await scan('Private'),
    await scan(JSON.stringify({version:2,sheets:[{rows:[['=SUM()']]},null]}),'private.khartoum')
  ])assert.deepEqual({...result},{error:'format'});
  assert.equal((await scan('old','book.xls')).error,'type');
  assert.equal((await inventory({name:'large.xlsx',size:16*1024*1024+1},names)).error,'size');
  const tooLong={version:2,sheets:[{rows:[['=SUM('+('1+'.repeat(16500))+'1)']]}]};
  assert.equal((await scan(JSON.stringify(tooLong),'book.khartoum')).error,'limit');
  assert.equal(await inventory(file(excel()),names,AbortSignal.abort()),null);
});
test('progress and cancellation stop publication of a partial scan',async()=>{
  let now=0;
  const load=vm.runInNewContext(code+'\nworksheetFiles.inventory',{
    DOMParser,performance:{now(){return now+=250}},TextDecoder,TextEncoder,setTimeout
  });
  const data={version:2,sheets:[{rows:[Array(50).fill('=ABS(-7)')]}]};
  const control=new AbortController(),seen=[];
  const result=await load(file(JSON.stringify(data),'sample.khartoum'),names,control.signal,(sheet,count)=>{
    seen.push([sheet,count]);
    control.abort();
  });
  assert.equal(result,null);
  assert.equal(seen.length,1);
  assert.equal(seen[0][0],1);
  assert(seen[0][1]<50);
});
test('a workbook without calls has no fabricated score',async()=>{
  const data={version:2,sheets:[{rows:[['=A1+B2','6','SUM()']]}]};
  const result=await scan(JSON.stringify(data),'book.khartoum');
  assert.deepEqual([result.formulas,result.known.size,result.unknown,result.withCalls],[1,0,0,0]);
});
