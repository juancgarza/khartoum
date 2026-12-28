'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Full-column formulas on blank cells, off-screen rows, color filters and printing',
async({run,p,press,go,assert,openFile,exportFile})=>{
  const load=()=>run(()=>{
    const s=sheet('Entries',[['Stage','Comment','Units','Reviewer','Number'],['Due','','1'],['Done','','2'],['Due','','3']]);
    put(s,0,40099,'Due');
    put(s,4,1,'=SEQUENCE(5)');
    const format={fill:{color:'#55aaff'}};
    s.rules=[
      {range:[1,1,3,1048575],rule:{type:'Formula',formula:'$A2="Due"',format}},
      {range:[4,1,4,1048575],rule:{type:'CellIs',operator:'GreaterThanOrEqual',formula:'3',format}},
      {range:[5,0,5,1048575],rule:{type:'Formula',formula:'MOD(ROW(),2)=0',format}},
    ];
    loadBook({name:'Review',index:0,sheets:[s]});
  });
  await load();
  const fill='rgb(85, 170, 255)';
  const shade=id=>p.locator('#cell-'+id).evaluate(td=>td.style.backgroundColor);
  for(const id of ['B2','C2','D2','D4','E4','E5','E6','F2','F6'])assert.equal(await shade(id),fill,id);
  for(const id of ['C3','D3','E2','E3','F7'])assert.equal(await shade(id),'',id);
  assert(await run(()=>model.pendingRules.every(v=>v.seen.size<1000)));
  await go('B40100');
  assert.equal(await shade('B40100'),fill);
  assert.equal(await shade('C40100'),fill);
  assert.equal(await shade('F40100'),fill);
  await go('A40100');await p.keyboard.type('Done');await press('Enter');
  assert.equal(await shade('B40100'),'');
  assert.equal(await shade('F40100'),fill);
  await press('Control+z');assert.equal(await shade('B40100'),fill);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/FullRules.xlsx',bytes);
  await openFile('Review copy.xlsx',bytes);await p.waitForFunction(()=>book.name==='Review copy');
  assert.equal(await shade('B2'),fill);
  assert.equal(await shade('E5'),fill);
  // Evaluate a print selection that has never been visited in the grid.
  const count=await run(()=>{
    const plan=printPlan('selection',printPreferences(current()),[1,40098,5,40100]);
    const paper=renderPaper(plan,0);
    return Array.from(paper.querySelectorAll('.paper-cell')).filter(el=>el.style.backgroundColor).length;
  });
  assert.equal(count,4);
  await run(()=>{
    change(()=>{current().autoFilter=[0,0,3,3]});
    updateFilter(1,{op:'cellColor',color:'#55aaff'});
  });
  assert.deepEqual(await run(()=>[1,2,3].map(y=>model.filteredRows[0].has(y))),[false,true,false]);
  await load();await go('F1048576');assert.equal(await shade('F1048576'),fill);
  assert(await run(()=>model.pendingRules.every(v=>v.seen.size<3000)));

  // A finite region well inside the output cap can still be quadratic.
  // This rule asks for every order's frequency in the entire order list.
  const state=await run(()=>{
    const s=sheet('Orders',seq(3400).map(i=>[String(i+1)]));
    put(s,0,3399,'1');
    s.rules=[{range:[1,0,1,3399],rule:{type:'Formula',formula:'COUNTIFS($A$1:$A$3400,A1)>1',
      format:{fill:{color:'#55aaff'}}}}];
    loadBook({name:'Duplicates',index:0,sheets:[s]});
    return model.pendingRules.map(v=>v.seen.size);
  });
  assert.equal(state.length,1);assert(state[0]<100);
  assert.equal(await shade('B1'),fill);
  assert.equal(await shade('B2'),'');
  await go('B3400');assert.equal(await shade('B3400'),fill);
  await go('A3400');await p.keyboard.type('5');await press('Enter');
  await go('B1');assert.equal(await shade('B1'),'');
  assert.equal(await shade('B5'),fill);

  // The viewport requests real column reads. Compare every result with a
  // normal, complete workbook probe, including sources not seen on screen.
  const checks=await run(()=>{
    const sheet1=sheet('Archive',seq(2100).map(i=>[String(i+1),i%2?'Y':'N',String(i%4),String(i+10)]));
    const sheet2=sheet('Other',[['B1','C1','D1','E1','A2100','14'],['','Y','F1']]);
    put(sheet2,6,1048575,'5');
    sheet1.rules=[{range:[4,0,4,2099],rule:{type:'Formula',formula:'$A1>2000',
      format:{fill:{color:'#55aaff'}}}}];
    loadBook({name:'Projection',index:0,sheets:[sheet1,sheet2],names:[{name:'stages',scope:null,formula:'Archive!$B$1:$B$2100'}]});
    const result=[];
    const loaded=()=>[...model.probeColumns?.values()||[]].filter(c=>!c.source.startsWith('ZP')).length;
    result.push(loaded());
    function compare(i,formulas){
      const queries=formulas.map((formula,y)=>({i,x:0,y,formula}));
      const answer=model.probe(queries,true);
      const partial=model.probeColumns;
      model.probeColumns=null;
      const normal=model.probe(queries,true);
      model.probeColumns=partial;
      result.push([JSON.stringify(answer)===JSON.stringify(normal),...answer.map(a=>a[0].text)]);
    }
    compare(0,['COUNTIF(stages,"Y")','INDEX(stages,2)="Y"','COUNTIFS(A:A,2089)','NOW()=NOW()']);
    result.push(loaded());
    compare(0,['IF(A2100>2000,INDIRECT("D2100"),1)','IFERROR(OFFSET(B1,0,1)+100,0)']);
    compare(1,['SUM(G:G)','SUMPRODUCT(G:G,G:G)','COUNTA(G:XFD)','SUM(Archive!D:D)']);
    compare(1,['INDIRECT(INDIRECT(INDIRECT(INDIRECT(A1))))']);
    result.push(model.probeColumns===null);
    return result;
  });
  assert.deepEqual(checks,[1,[true,'1050','TRUE','1','TRUE'],2,[true,'2109','100'],
    [true,'5','25','1','2224950'],[true,'A2100'],true]);
  await go('E2100');assert.equal(await shade('E2100'),fill);
  await go('A2100');await p.keyboard.type('10');await press('Enter');
  assert.equal(await shade('E2100'),'');
  await press('Control+z');assert.equal(await shade('E2100'),fill);
});
