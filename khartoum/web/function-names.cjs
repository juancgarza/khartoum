'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Bare functions, omitted seeds, local lambdas and Excel function spellings',
async({p,run,assert,openFile,exportFile})=>{
  const tests=[
    ['BYROW(A1:B3,SUM)','_xlfn.BYROW(A1:B3,_xleta.SUM)'],
    ['SCAN(0,B1:B3,MAX)','_xlfn.SCAN(0,B1:B3,_xleta.MAX)'],
    ['MAP(A1:A3,B1:B3,PRODUCT)','_xlfn.MAP(A1:A3,B1:B3,_xleta.PRODUCT)'],
    ['REDUCE(,A1:A3,PRODUCT)','_xlfn.REDUCE(,A1:A3,_xleta.PRODUCT)'],
    ['BYCOL(A1:B3,MIN)','_xlfn.BYCOL(A1:B3,_xleta.MIN)'],
    ['MAKEARRAY(2,3,PRODUCT)','_xlfn.MAKEARRAY(2,3,_xleta.PRODUCT)'],
    ['LET(total,LAMBDA(q,SUM(q)),BYCOL(A1:B3,total))',
      '_xlfn.LET(_xlpm.total,_xlfn.LAMBDA(_xlpm.q,SUM(_xlpm.q)),_xlfn.BYCOL(A1:B3,_xlpm.total))'],
    ['REDUCE(,A1:A3,VSTACK)','_xlfn.REDUCE(,A1:A3,_xleta.VSTACK)'],
    ['REDUCE(0,A1:A3,Pair)','_xlfn.REDUCE(0,A1:A3,Pair)']
  ];
  const more=[
    ['STDEV.S(A1:A3)+NORM.S.DIST(2,TRUE)+ABS(-1)','_xlfn.STDEV.S(A1:A3)+_xlfn.NORM.S.DIST(2,TRUE)+ABS(-1)'],
    ['"STDEV.S(9)"&ISFORMULA(B1)','"STDEV.S(9)"&_xlfn.ISFORMULA(B1)'],
    ['SUM(Data[BYROW],\'STDEV.S\'!C1)','SUM(Data[BYROW],\'STDEV.S\'!C1)'],
    ['MAP(MAX,A1:A3,SUM)','_xlfn.MAP(MAX,A1:A3,_xleta.SUM)'],
    ['SORT(FILTER(A1:A4,B1:B4>5))','_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A1:A4,B1:B4>5))'],
    ['BETA.DIST(1,2,3,TRUE)','_xlfn.BETA.DIST(1,2,3,TRUE)'],
    ...['NETWORKDAYS.INTL','WORKDAY.INTL','ISO.CEILING'].map(f=>[f+'(1,2)',f+'(1,2)'])
  ];
  assert.deepEqual(await run(items=>items.map(([source])=>{
    const xml=encodeFormula(source);
    return [decodeFormula(xml).slice(1),xml];
  }),[...tests,...more]),[...tests,...more]);
  await run(items=>{
    const data=sheet('Racing',[['2','5'],['3','8'],['5','4']]);
    for(const [j,[text]] of items.entries())put(data,0,j*4+4,'='+text);
    loadBook({name:'Callback',index:0,sheets:[data],names:[{name:'Pair',formula:'LAMBDA(acc,x,acc+x)'}]});
  },tests);
  const grid=()=>run(n=>Array.from({length:n},(_,j)=>{
    const y=j*4+4,shape=model.getCellArrayStructure(0,y+1,1).DynamicAnchor||[1,1];
    return Array.from({length:shape[1]},(_,r)=>Array.from({length:shape[0]},(_,x)=>valueAt(x,y+r)).join(',')).join('|');
  }),tests.length);
  const first=['7|11|9','5|8|8','10|24|20','30','2,4','1,2,3|2,4,6','10,17','2|3|5','10'];
  assert.deepEqual(await grid(),first);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  const data=strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  for(const [,spelling] of tests)assert(data.includes(spelling),spelling);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Callback.xlsx',bytes);
  await openFile('Callback2.xlsx',bytes);await p.waitForFunction(()=>book.name==='Callback2');
  assert.deepEqual(await grid(),first);
  await run(()=>writeCells(()=>set(0,0,'6')));
  assert.deepEqual(await grid(),['11|11|9','5|8|8','30|24|20','90','3,4','1,2,3|2,4,6','14,17','6|3|5','14']);
});
