'use strict';
// This check grants no file picker, SQL session or refresh capability.
// Rebuild a single result entirely from accessible workbook cells and
// generated series. Neither the query text nor proposed values leave here.
function validateRefreshCheck(args){
  agentRequire(!!args.table!==!!args.sheet,'Choose one linked table or one linked result sheet.');
}
function agentRefreshTarget(scope,args){
  validateRefreshCheck(args);
  const hit=args.table?tableByName(args.table):null;
  const i=hit?.i??(args.sheet?scope.sheetId(args.sheet):-1);
  const missing='Choose a linked Power Query result in a granted visible worksheet.';
  agentRequire(scope.tabs().includes(i),missing);
  const s=book.sheets[i],t=hit?.table;
  agentRequire(t?t.queryName&&t.header&&!t.totals&&t.columns.every(c=>!c.formula):s.query?.source==='transform',missing);
  const range=t?t.range:[0,0,s.query.width-1,s.query.height-1];
  return {i,s,t,range,plan:t?queryConnection(t).plan:s.query.plan};
}
function queryGrant(scope,i,range){
  const [l,t,r,d]=range;
  safeArea(l,t,r,d);
  agentRequire(scope.visibleRange(auditId(i,l,t),auditId(i,r,d)),
    'Grant all input and result sheets. Show every query cell, including filtered rows and headings.');
}
function agentRefreshFrame(scope,target){
  const calc=scope.calc||model;
  agentRequire(calc.calculationMode==='auto'&&!calc.pendingCalculation?.size,
    'Recalculate in automatic mode before checking a refresh.');
  const cache=new Map(),visiting=new Set(),sources=[];
  let cells=0,steps=0,queries=0;
  const bound='Check a smaller query with up to 32 plans, 256 steps and one million input cells.';
  function calculate(inputs,operations){
    steps+=operations.length;
    agentRequire(steps<=256,bound);
    return agentTableCalculate(engine.transform_data,{inputs,steps:operations,day_first:book.dateOrder==='DMY'},calc.lastCalculation);
  }
  function source(input){
    if(input.kind==='connection'){
      const record=book.transforms?.find(c=>c.name.toUpperCase()===input.name.toUpperCase());
      agentRequire(record&&!visiting.has(record)&&visiting.size<32,'Review the connection dependencies in Khartoum.');
      if(cache.has(record))return cache.get(record);
      visiting.add(record);
      const frame=run(record.plan);
      visiting.delete(record);cache.set(record,frame);
      return frame;
    }
    if(input.kind==='series'){
      const {name,series,count,start,delta}=validQuerySeries(input);
      return calculate([{columns:[name],cells:[]}],[transformRecord({op:'sequence',mode:series,count,args:[String(start),String(delta)]})]);
    }
    agentRequire(input.kind==='range'||input.kind==='sheet',
      'Use workbook inputs only. Make file snapshots editable before checking a query. SQL is unavailable.');
    const area=transformArea(input),{i,range,table}=area;
    agentRequire(scope.tabs().includes(i)&&(!table||table.header)&&
      (target.t?table!==target.t:book.sheets[i]!==target.s),'Use visible, granted inputs outside this result.');
    const rect=table?table.range:range;
    if(i===target.i){
      agentRequire(!overlap(target.range,rect),'Use input cells outside this result.');
      sources.push(rect);
    }
    queryGrant(scope,i,rect);
    agentRequire(cells+(range[2]-range[0]+1)*(range[3]-range[1]+1)<=1000000,bound);
    return transformBlock(book,calc,area,input.header!==false);
  }
  function run(plan){
    agentRequire(++queries<=32,bound);
    validTransform(plan);
    const inputs=[],operations=[];
    function read(input){
      const frame=source(input);
      cells+=frame.cells.length;
      agentRequire(cells<=1000000,bound);
      inputs.push(frame);
      return inputs.length-1;
    }
    read(plan.source);
    for(const step of plan.steps){
      const index=step.other&&step.other.kind!=='current'?read(step.other):0;
      operations.push(transformRecord(step,index));
    }
    return calculate(inputs,operations);
  }
  const frame=run(target.plan);
  if(sources.length){
    const [l,t]=target.range,{rows,cols}=transformShape(frame);
    agentRequire(sources.every(rect=>!overlap([l,t,l+cols-1,t+rows],rect)),
      'Move the inputs outside the expanded result.');
  }
  return frame;
}
function agentRefreshReview(scope,args){
  const target=agentRefreshTarget(scope,args),{i,s,t,range}=target;
  const [l,top,r,d]=range,calc=scope.calc||model;
  queryGrant(scope,i,range);
  const frame=agentRefreshFrame(scope,target);
  const {cols,rows}=transformShape(frame),priorRows=d-top,priorCols=r-l+1;
  queryGrant(scope,i,[l,top,l+cols-1,top+rows]);
  const {limit=12,offset=0,tolerance=0}=args;
  const items=[];
  let checked=0,failed=0,affected=0,errors=0;
  function difference(a,b){
    if(b?.startsWith('e')){errors++;return 'error'}
    if(a===undefined)return 'added';
    if(b===undefined)return 'removed';
    if(a===b)return '';
    if(/^[ndt]/.test(a)&&/^[ndt]/.test(b))return Math.abs(+a.slice(1)-Number(b.slice(1)))<=tolerance?'':'value';
    if(!a||!b||a[0]!==b[0])return 'type';
    return 'value';
  }
  for(let y=0;y<=Math.max(priorRows,rows);y++){
    const first=failed;
    for(let x=0;x<Math.max(priorCols,cols);x++){
      const old=y<=priorRows&&x<priorCols,fresh=y<=rows&&x<cols;
      if(!old&&!fresh)continue;
      const before=old?transformCell(book,calc,i,l+x,top+y):undefined;
      const after=fresh?(y?frame.cells[(y-1)*cols+x]:'s'+frame.columns[x]):undefined;
      checked++;
      const kind=difference(before,after);
      if(!kind)continue;
      if(failed>=offset&&items.length<limit)items.push({address:agentAddress(i,l+x,top+y),kind:y?kind:'header'});
      failed++;
    }
    if(y&&failed>first)affected++;
  }
  const end=offset+items.length;
  const result={sheet:s.name,...t?{table:t.name}:{},rows:priorRows,columns:priorCols,
    refreshedRows:rows,refreshedColumns:cols,affected,errors,checked,passed:checked-failed,failed,ok:failed===0,
    total:failed,items,next:end<failed?end:null};
  return {target,frame,result};
}
function agentCheckRefresh(scope,args){return agentRefreshReview(scope,args).result}
