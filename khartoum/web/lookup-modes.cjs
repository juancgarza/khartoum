'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Lookup fields, regular expressions and ordered searches',async({p,run,assert,exportFile,openFile,press})=>{
  const read=r=>run(r=>{
    const out=[];
    areaRange(rangeOf(r),(x,y)=>out.push(model.getCell(book.index,y+1,x+1)?.text));
    return out;
  },r);
  await run(()=>loadBook({name:'Tickets',index:0,sheets:[sheet('Tickets',[
    ['Code','Section','Price','Requested','Price','Section'],
    ['KH-11','Balcony','12','KH-42','=VLOOKUP(D2:D4,A2:C5,{3,2},FALSE)'],
    ['BA-80','Ground','20','XX-00'],
    ['KH-42','Ground','25','KH-11'],
    ['kh-43','Balcony','10'],
    ['=XLOOKUP("^KH-[0-9]+",A2:A5,B2:C5,"Missing",3,-1)','','=XMATCH("^KH-",A2:A5,3,-1)'],
    ['=HLOOKUP({"KH-11","KH-42"},TRANSPOSE(A2:C5),{2;3},0)'],
    [],
    ['=XMATCH({"^BA-","[","^kh-","^xx-"},A2:A5,3)'],
    ['=IFNA(VLOOKUP("BA-80",A2:C5,{1,0,3,7},0),0)'],
    ['From code','Through code','Range total','First row'],
    ['KH-11','KH-42','=SUM(XLOOKUP(A12,A2:A5,C2:C5):XLOOKUP(B12,A2:A5,C2:C5))','=ROW(XLOOKUP(A12,A2:A5,C2:C5))'],
    ['=ADDRESS({1;2},{1,28},4)','','=ADDRESS(-1,0,4,FALSE)'],
    ['','','=INDIRECT("C02")'],
    ['=SUM(OFFSET(C4,0,0,-3,1))']
  ])]}));
  const check=async()=>{
    assert.deepEqual(await read('E2:F4'),['25','Ground','#N/A','#N/A','12','Balcony']);
    assert.deepEqual(await read('A6:C6'),['Ground','25','3']);
    assert.deepEqual(await read('A7:B8'),['Balcony','Ground','12','25']);
    assert.deepEqual(await read('A9:D9'),['2','#VALUE!','4','#N/A']);
    assert.deepEqual(await read('A10:D10'),['BA-80','#VALUE!','20','#REF!']);
    assert.deepEqual(await read('C12:D12'),['57','2']);
    assert.deepEqual(await read('A13:C14'),['A1','AB1','R[-1]C','A2','AB2','12']);
    assert.deepEqual(await read('A15'),['57']);
  };
  await check();
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Lookups.xlsx',bytes);
  const xml=strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  for(const [address,name] of [['E2:F4','VLOOKUP'],['A6:B6','_xlfn.XLOOKUP'],['A7:B8','HLOOKUP'],['A9:D9','_xlfn.XMATCH']])
    assert.ok(xml.includes('<f t="array" ref="'+address+'">'+name+'('),address);
  assert.ok(xml.includes('SUM(_xlfn.XLOOKUP(A12,A2:A5,C2:C5):_xlfn.XLOOKUP(B12,A2:A5,C2:C5))'));
  assert.ok(xml.includes('<f t="array" ref="A13:B14">ADDRESS('));
  await openFile('Roundtrip.xlsx',bytes);
  await p.waitForFunction(()=>book.name==='Roundtrip');await check();
  await run(()=>writeCells(()=>set(0,11,'BA-80')));
  assert.deepEqual(await read('C12:D12'),['45','3']);
  await run(()=>writeCells(()=>set(2,2,'25')));
  assert.deepEqual(await read('C12:D12'),['50','3']);
  assert.deepEqual(await read('A15'),['62']);
  await press('Control+z');await press('Control+z');await check();
  await run(()=>writeCells(()=>set(0,4,'KH-43')));
  assert.deepEqual(await read('A6:C6'),['Balcony','10','4']);
  await press('Control+z');await check();

  // Non-uniform gaps and a non-power-of-two length exercise both ends,
  // all exact matches and every missing integer between keys. Find the
  // expected positions with a separate linear walk over the input data.
  let value=-300;
  const asc=Array.from({length:257},(_,i)=>value+=1+(i*i+3*i+7)%9);
  const q=Array.from({length:asc.at(-1)-asc[0]+9},(_,i)=>asc[0]-4+i);
  const cols=[asc,asc.slice().reverse()];
  const results=await run(({cols,q})=>{
    const wb=new BloodWorkbook(['Prices']);
    for(const [c,arr] of [...cols,q].entries())arr.forEach((v,i)=>wb.setUserInput(0,i+1,c+1,String(v)));
    let c=4;
    for(const [j,list] of cols.entries())for(const mode of [-1,0,1]){
      const src=(j?'B1:B':'A1:A')+list.length;
      const tail=mode+','+(j?-2:2)+')';
      wb.setUserInput(0,1,c++,'=XMATCH(C1:C'+q.length+','+src+','+tail);
      wb.setUserInput(0,1,c++,'=XLOOKUP(C1:C'+q.length+','+src+','+src+',-9999,'+tail);
    }
    wb.setUserInput(0,1,c,'=SUM(XMATCH(SEQUENCE(6000),SEQUENCE(6000),0,2))');
    wb.evaluate();
    return [wb.getCell(0,1,c).text,Array.from({length:c-4},(_,x)=>q.map((_,i)=>wb.getCell(0,i+1,4+x)?.text))];
  },{cols,q});
  assert.equal(results[0],'18003000');
  let x=0;
  for(const column of cols)for(const mode of [-1,0,1]){
    const keys=q.map(n=>asc.find(v=>v===n)??(mode===0?undefined:mode>0?asc.find(v=>v>n):asc.findLast(v=>v<n)));
    assert.deepEqual(results[1][x++],keys.map(n=>n==null?'#N/A':String(column.indexOf(n)+1)));
    assert.deepEqual(results[1][x++],keys.map(n=>String(n??-9999)));
  }
  console.log(12*q.length+' binary search results agree with a linear walk.');

  // More than 32M pairs per exact search. Duplicates, blanks and errors
  // are interleaved. Indexing must survive source edits and re-evaluation.
  const rows=6000;
  const lists=await run(rows=>{
    const wb=new BloodWorkbook(['Tickets']);
    for(let i=1;i<=rows;i++){
      const id=(i*37)%4093;
      if(i%31)wb.setUserInput(0,i,1,i%47?'TK-'+id:'=NA()');
      wb.setUserInput(0,i,2,String(i*2));
      wb.setUserInput(0,i,3,'tk-'+(i%4201));
    }
    const formulas=['=VLOOKUP(C1:C6000,A1:B6000,2,0)','=MATCH(C1:C6000,A1:A6000,0)',
      '=XLOOKUP(C1:C6000,A1:A6000,B1:B6000,-1,0,-1)','=XMATCH(C1:C6000,A1:A6000,0,-1)'];
    formulas.forEach((f,i)=>wb.setUserInput(0,1,i+4,f));
    const read=()=>{
      wb.evaluate();
      return formulas.map((_,c)=>Array.from({length:rows},(_,r)=>wb.getCell(0,r+1,c+4)?.text));
    };
    const first=read();
    wb.setUserInput(0,1,1,'tk-4098');wb.setUserInput(0,1,2,'111');
    wb.setUserInput(0,rows,1,'TK-4098');wb.setUserInput(0,rows,2,'222');
    return [first,read()];
  },rows);
  for(const [edit,results] of lists.entries()){
    const first=new Map(),last=new Map();
    for(let i=1;i<=rows;i++){
      const replaced=edit&&(i===1||i===rows);
      if(!replaced&&(!(i%31)||!(i%47)))continue;
      const key=replaced?4098:i*37%4093;
      const rec={row:i,price:replaced?(i===1?111:222):i*2};
      if(!first.has(key))first.set(key,rec);
      last.set(key,rec);
    }
    const want=(map,field,empty='#N/A')=>Array.from({length:rows},(_,i)=>String(map.get((i+1)%4201)?.[field]??empty));
    assert.deepEqual(results,[want(first,'price'),want(first,'row'),want(last,'price','-1'),want(last,'row')]);
  }
  console.log('48,000 exact lookup results checked before and after edits.');
});
