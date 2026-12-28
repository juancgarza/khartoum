'use strict';
// A check is one assertion. Every amount must be a visible number or
// a true blank, and the selected policy must reconcile. The address
// page explains the result. It never limits what Blood actually checks.
function validateRoundingCheck({range,table,field,target,basis='both'}){
  agentRequire(!!range!==!!table&&!!table===!!field,'Choose one amount range or a table and its amount field.');
  agentRequire(basis==='both'||target,'Give a recorded total to check a single rounding method.');
}
function roundingSource(scope,{range,table,field}){
  if(range){
    const {i,range:[x,top,right,bottom]}=scope.area(range);
    agentRequire(x===right,'Use a single column without its heading or total.');
    return {i,x,top,bottom};
  }
  const found=tableByName(table);
  const invalid='Use an exact field name in a visible table with accessible headings.';
  agentRequire(found&&scope.tabs().includes(found.i),invalid);
  const {i,table:t}=found,[left,y,right]=t.range;
  agentRequire(t.header!==false&&scope.visibleRange(auditId(i,left,y),auditId(i,right,y)),invalid);
  const [,top,,bottom]=tableBody(t),index=t.columns.findIndex(c=>c.name===field);
  if(index<0&&scope.pendingColumn?.table===t.name&&scope.pendingColumn.name===field){
    return {i,top,bottom,missing:true};
  }
  agentRequire(index>=0&&t.columns.filter(c=>c.name===field).length===1,invalid);
  return {i,x:left+index,top,bottom,table:t.name,field};
}
// Evaluate rule-dependent masks against the same calculation as the
// numbers, including the simulated workbook used for proposal review.
function roundingCells(scope,{i,x,top,bottom}){
  const calc=scope.calc||model,s=book.sheets[i],cells=[],hidden=[];
  for(let y=top;y<=bottom;y++)agentRequire(scope.visible(i,x,y,calc),
    'Show all rows and columns and grant access to each cell in the check.');
  return withAgentWorkbook({...book,index:i},calc,()=>{
    if(s.rules?.length)prepareRuleWindow(calc,i,[x],Array.from({length:bottom-top+1},(_,j)=>top+j));
    for(let y=top;y<=bottom;y++){
      const raw=transformCell(book,calc,i,x,y),kind=raw[0];
      // Do not send text, error messages or formulas to the calculation.
      cells.push(kind==='n'?raw:kind||'');
      let suppressed=false;
      if(kind==='n'){
        const value=+raw.slice(1),style=sheetCellStyle(s,x,y);
        const st=s.rules?.length?conditionalStyle(x,y,style):style;
        suppressed=!!(st.hideValue||s.hideZeros&&value===0||
          (st.numFmt&&!renderedValue(String(value),value,st).trim()));
      }
      hidden.push(suppressed?'1':'0');
    }
    return {cells,hidden:hidden.join('')};
  });
}
function agentCheckRounding(scope,args){
  validateRoundingCheck(args);
  const {places=2,basis='both',showAmounts=false,target}=args;
  agentRequire(!(scope.calc||model).pendingCalculation?.size,'Recalculate the workbook before checking rounding.');
  const source=roundingSource(scope,args),{i,x,top,bottom}=source;
  const rows=bottom-top+1;
  agentRequire(rows>=1&&rows<=100000,'Choose 1 to 100,000 amounts.');
  const recorded=target?scope.point(target):null;
  const common={places,basis,rows,...(recorded?{target:recorded.address}:{})};
  if(source.missing)return {...common,missing:true,numbers:0,blanks:0,errors:0,invalid:0,hidden:0,changed:0,
    drift:false,matches:'incomplete',checked:1,passed:0,failed:1,ok:false,...agentPage([],args)};
  let amount='',badTarget=false,hiddenTarget=false;
  if(recorded){
    const {i:tab,x:col,y}=recorded;
    agentRequire(tab!==i||col!==x||y<top||y>bottom,'Keep the recorded total outside the list of amounts.');
    const sample=roundingCells(scope,{i:tab,x:col,top:y,bottom:y});
    badTarget=sample.cells[0][0]!=='n';
    hiddenTarget=sample.hidden==='1';
    if(!badTarget)amount=sample.cells[0];
  }
  const data=roundingCells(scope,source);
  let answer;
  try{
    answer=agentTableCalculate(engine.check_rounding,{...data,places,basis:badTarget?'both':basis,target:amount});
  }catch(error){
    if(error.message==='Use smaller amounts or fewer places to stay within 15 digits.')throw new WorkbookToolError(error.message);
    throw error;
  }
  const {numbers,blanks,changed,errors,invalid,hidden,target_changed:targetChanged}=answer;
  const matches=badTarget?'incomplete':answer.matches;
  const ok=answer.passed&&!badTarget&&!hiddenTarget&&!hidden.length;
  const result={...common,range:agentAddress(i,x,top)+':'+ref(x,bottom),
    numbers,blanks,changed:changed.length,hidden:hidden.length,errors:errors.length,invalid:invalid.length,
    ...(recorded?{badTarget,hiddenTarget,targetChanged}:{}),matches,drift:answer.drift,
    checked:1,passed:Number(ok),failed:Number(!ok),ok};
  if(showAmounts&&matches!=='incomplete'){
    result.amounts={lines:analysisNumber(answer.lines),once:analysisNumber(answer.once),delta:analysisNumber(answer.delta),
      ...(recorded?{target:analysisNumber(answer.target)}:{}),
      ...(answer.drift?{sheetLines:analysisNumber(answer.sheet_lines),sheetOnce:analysisNumber(answer.sheet_once)}:{})};
  }
  // Invalid inputs first. A value can be both suppressed and rounded.
  const items=[],seen=new Set(hidden);
  if(badTarget||hiddenTarget)items.push({address:recorded.address,kind:badTarget?'invalid_target':'hidden_target'});
  const row=(n,kind)=>items.push({address:agentAddress(i,x,top+n-1),kind});
  for(const n of errors)row(n,'error');
  for(const n of invalid)row(n,'invalid');
  const rounded=new Set(changed);
  for(const n of hidden)row(n,rounded.has(n)?'hidden_rounded':'hidden');
  for(const n of changed)if(!seen.has(n))row(n,'rounded');
  return {...result,...agentPage(items,args)};
}
