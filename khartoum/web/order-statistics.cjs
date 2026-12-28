'use strict';
require('./harness.cjs')('Repeated sorts, live changes, Excel order statistics and recalculation',
async({run,assert})=>{
  const result=await run(()=>{
    const data=Array.from({length:400},(_,n)=>[String(n+1),String(n%3)]);
    const picks=Array.from({length:48},(_,n)=>[
      String(n+1),
      '=SMALL(IF((Sales!$B$1:$B$400=$F$1)*(Sales!$A$1:$A$400>0),ROW(Sales!$A$1:$A$400)),A'+(n+1)+')',
      '=LARGE(Sales!$A$1:$A$400,A'+(n+1)+')',
      '=RANK.EQ(A'+(n+1)+',Sales!$A$1:$A$400,1)',
      '=MEDIAN(Sales!$A$1:$A$400)'
    ]);
    picks[0].push('0');
    loadBook({name:'Sorted',index:0,sheets:[sheet('List',picks),sheet('Sales',data)]});
    const initial=model.dependencies,record=()=>[valueAt(1,0),valueAt(1,47),valueAt(2,0),valueAt(3,1),valueAt(4,47)];
    const summary=[record()];
    const verify=()=>{
      const full=freshModel();
      if(!sameAgentResults(model,full))throw Error('Edit and full workbook disagree');
      const graph=m=>JSON.stringify([...m.dependencies.reads].sort((a,b)=>a[0]-b[0]));
      if(graph(model)!==graph(full))throw Error('Different dependencies after recalculation');
    };
    verify();
    writeCells(()=>set(5,0,'2'));verify();summary.push(record());
    const partial=initial===model.dependencies;
    writeCells(()=>set(0,0,'5'));verify();summary.push(record());
    switchTo(1);writeCells(()=>set(0,399,'-2'));verify();
    switchTo(0);summary.push(record());
    historyStep(undo,redo);verify();switchTo(0);summary.push(record());
    return {partial,summary};
  });
  assert.deepEqual(result,{
    partial:true,summary:[
      ['1','142','400','2','200.5'],
      ['3','144','400','2','200.5'],
      ['15','144','396','2','200.5'],
      ['15','144','395','3','199.5'],
      ['15','144','396','2','200.5']
    ]
  });
});
