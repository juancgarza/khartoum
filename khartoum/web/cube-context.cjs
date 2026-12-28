'use strict';
const fs=require('node:fs'),{zipSync,unzipSync}=require('fflate');
require('./harness.cjs')('Filter context, reconstructed model reports, text and formula fallback',
async({p,run,press,assert,exportFile,openFile})=>{
  const details=await run(()=>{
    loadBook({name:'Blank',index:0,sheets:[sheet('Overview',[['Nothing overwritten']])]});
    const table=(name,headers,rows)=>({name,count:rows.length,
      columns:headers.map((name,j)=>({name,items:rows.map(r=>String(r[j])),language:2057}))});
    const totals=[
      ['Value','SUM([Value])'],
      ['In group','IF(ISFILTERED(Agents[Group]),COUNTROWS(Orders))'],
      ['Distinct','IF(HASONEVALUE(Orders[Agent]),SUM([Value]))'],
      ['High','CALCULATE([Value], Orders[Value]>=50)'],
      ['North','CALCULATE([Value], Agents[Group]="North")'],
      ['Open','CALCULATE([Value],ALL(Agents))'],
      ['Single','IF(HASONEFILTER(Agents[Group]),1,0)'],
      ['Formatted','FORMAT([Value],"Currency")'],
      ['Missing','OTHER([Unknown])']
    ];
    const sources=['[Agents].[Group].[Group]','[Orders].[Period].[Period]'];
    const member=(n,value)=>({field:sources[n],label:value,value});
    const group=(name,period)=>({items:[...(name?[member(0,name)]:[]),...(period?[member(1,period)]:[])]});
    const view={name:'Overview',first:[1,1],rowFields:sources,colFields:[],
      values:totals.map(([name])=>({field:'[Measures].'+mdxQuote(name),show:'normal',caption:name})),
      rows:[group('North'),group('North','Apr'),group('North','May'),group('South'),group()],
      cols:totals.map((_,j)=>({items:[],measure:j+1}))};
    const catalog={
      tables:[
        table('Orders',['Agent','Period','Value','Spare'],[[1,'Apr',40,'x'],[2,'Apr',50,'x'],[1,'May',5,'x'],[3,'May',120,'x']]),
        table('Agents',['Key','Group','Spare'],[[1,'North','y'],[2,'North','y'],[3,'South','y'],[4,'West','y']])],
      links:[{from:'Orders',field:'Agent',table:'Agents',key:'Key'}],
      commands:totals.map(([n,v])=>"CREATE MEASURE 'Orders'["+n+']='+v+';'),
      reports:[{sheet:'Input',view}],read:(col,n)=>col.items.slice(0,n)
    };
    const state=storageSelection(catalog),primary='Orders',report=storageReports(catalog,state,primary)[0];
    selectStorageReport(catalog,state,report);
    const plan=()=>storagePlan(catalog,state,primary,true,report);
    let blocked=false;
    state[0].count=2;
    try{plan()}catch{blocked=true}
    state[0].count=4;
    importStorage(catalog,plan());
    return [blocked,report.metrics.size,state.map(s=>s.fields.size),book.sheets.length,current().name,book.dataModel.links.length];
  });
  assert.deepEqual(details,[true,8,[3,2],4,'Overview 2',1]);
  const values=()=>run(()=>seq(5).map(j=>seq(8).map(x=>valueAt(x+2,j+1))));
  const expected=[
    ['95','3','','50','95','215','1','£95.00'],
    ['90','2','','50','90','90','1','£90.00'],
    ['5','1','5','','5','125','1','£5.00'],
    ['120','1','120','120','95','215','1','£120.00'],
    ['215','','','170','95','215','0','£215.00']
  ];
  assert.deepEqual(await values(),expected);
  await press('Control+z');assert.equal(await run(()=>book.sheets.length),1);
  await press('Control+y');assert.deepEqual(await values(),expected);
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Contexts.xlsx',file);
  await openFile('Saved.xlsx',file);await p.waitForFunction(()=>book.name==='Saved');
  assert.deepEqual(await values(),expected);
  await run(()=>{switchTo(2);writeCells(()=>set(2,1,'42'));switchTo(1)});
  assert.equal((await values())[4][7],'£217.00');
  const parts=unzipSync(file);delete parts['customXml/item1.xml'];
  await openFile('Portable.xlsx',Buffer.from(zipSync(parts)));
  await p.waitForFunction(()=>book.name==='Portable');
  assert.equal(await run(()=>book.dataModel),undefined);
  assert.deepEqual(await values(),expected);
});
