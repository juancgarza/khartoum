'use strict';
// Worksheet only. The caller chooses one address. The existing worksheet
// formula and its direct dependents are the only sources of text to write.
// This module is never packed into the read-only workbook tool library.
const spillMoved='The workbook or destination changed. Preview the move again.';
function* spillMovePlan(origin,destination){
  agentCheckCalc();
  const scope=agentScope(),{shape,summary}=spillInspection(scope,origin);
  const {i,x,y,columns,rows,cells}=shape,s=book.sheets[i],from=[x,y,x,y];
  agentRequire(i===book.index&&['edge','blocked'].includes(summary.state)&&cells<=blockLimit,spillMoved);
  const original=s.rows[y]?.[x];
  agentRequire(original&&inputText(original).startsWith('=')&&spillSite(scope,i,from,false)&&!s.arrayTargets?.[ref(x,y)],
    'Choose an unprotected spill formula outside linked or annotated cells, tables and merged ranges.');
  agentRequire(isA1Address(destination),'Type a single destination cell on this sheet, such as F7.');
  const [l,t]=position(destination.toUpperCase().replaceAll('$',''));
  const area=[l,t,l+columns-1,t+rows-1];
  agentRequire(area[2]<maxCols&&area[3]<maxRows,'The result would cross the worksheet edge. Start closer to A1.');
  agentRequire(spillSite(scope,i,area),'Choose an empty, visible range outside notes, validation, tables, linked data and other worksheet objects.');
  const edits=[],name=s.name.toLowerCase(),tabs=book.sheets.map(s=>s.name);
  const uncertain='A larger range, indirect address or sheet span may still need the original cell. Check those references before moving.';
  const change=movedReferenceText(i,from,i,l,t,({token},parts,qualifier,tab)=>{
    // A complete point can follow a move. A larger range that merely
    // contains it would keep reading the vacated cell. Do not guess how
    // to split that range or how to rebind an address constructed as text.
    agentRequire(!token.call||!['INDIRECT','OFFSET'].includes(token.Ident.toUpperCase()),uncertain);
    if(!parts.length)return;
    const span=spanIndices(qualifier,tabs);
    if(span?i<span[0]||i>span[1]:qualifier?qualifier.toLowerCase()!==name:tab!==i)return;
    const a=parts[0],b=parts.at(-1);
    if(Math.min(a.column,b.column)<=x+1&&Math.max(a.column,b.column)>=x+1&&
      Math.min(a.row,b.row)<=y+1&&Math.max(a.row,b.row)>=y+1){
      agentRequire(!span&&a.column===b.column&&a.row===b.row,uncertain);
    }
  });
  let visited=0;
  for(const {source,field,i:tab,x:cx,y:cy,implicit} of workbookFormulas()){
    if(++visited%256===0)yield;
    const before=implicit?'='+source[field]:source[field];
    const next=change(before,tab,cx,cy);
    if(next===before)continue;
    agentRequire(tab!==i||!Number.isInteger(cx)||!Number.isInteger(cy)||!inRect(cx,cy,shape.area),
      'A formula inside the blocked range depends on this spill. Review that formula before moving.');
    agentRequire(typeof field==='number'&&!(tab===i&&cx===x&&cy===y)&&
      spillSite(scope,tab,[cx,cy,cx,cy],false),
      'A dependent definition or formula cannot safely follow this move. Check named ranges, hidden cells and protected or structured references.');
    edits.push({i:tab,x:cx,y:cy,before,next});
  }
  return {i,x,y,original,origin,area,edits};
}
function writeSpillMove(target,{i,x,y,area:[l,t],original,edits}){
  const s=target.sheets[i];
  agentRequire(s.rows[y]?.[x]===original&&!s.rows[t]?.[l],spillMoved);
  put(s,x,y,'');
  put(s,l,t,original);
  for(const item of edits){
    const sheet=target.sheets[item.i];
    agentRequire(sheet.rows[item.y]?.[item.x]===item.before,spillMoved);
    put(sheet,item.x,item.y,item.next);
  }
}
// Check every result, including cells outside the proposed output. Reject
// filter changes, newly introduced errors and effects we cannot display.
function* spillMoveResults(plan,test){
  const {i,x,y,area:[l,t,r,d],edits}=plan,scope=agentScope();
  const first=test.getCell(i,t+1,l+1);
  agentRequire(sameAgentData(first?.array?.DynamicAnchor,[r-l+1,d-t+1])&&!test.getCell(i,y+1,x+1),
    'The moved formula did not fill the expected rectangle. Check the destination or the calculation.');
  const samples=new Map();
  const add=(i,x,y,edit)=>{
    const point=scope.at(i,x,y);
    agentRequire(scope.visible(i,x,y,test),'A changed result would be hidden. Check filters and protection.');
    samples.set(point.id,{address:point.address,before:agentValue(point),after:agentValue(point,test),edit});
  };
  for(const e of edits)add(e.i,e.x,e.y,e);
  let visited=0,cleared=0,changed=0;
  for(const [tab,{cells:left}] of model.results.entries()){
    const right=test.results[tab].cells;
    agentRequire(model.filteredRows[tab].size===test.filteredRows[tab].size&&
      [...model.filteredRows[tab]].every(y=>test.filteredRows[tab].has(y)),'This move would change which rows are visible.');
    function check(key,old,next){
      if(old?.text===next?.text&&old?.type===next?.type&&sameAgentData(old?.array,next?.array)&&sameAgentData(old?.blocked,next?.blocked))return;
      agentRequire(next?.type!==16,'A new or different error appeared on the copy. Choose a different location or check the formulas.');
      if(old?.type===16)cleared++;
      const col=key%maxCols,row=Math.floor(key/maxCols);
      if(tab===i&&(col===x&&row===y||inRect(col,row,plan.area)))return;
      changed++;
      // Other spills can only change values. Another array changing
      // shape might silently occupy or release unrelated cells.
      agentRequire(sameAgentData(old?.array,next?.array),'A different array would resize. Review that calculation first.');
      agentRequire(scope.visible(tab,col,row,test),'Another result would change outside the visible worksheets.');
      if(samples.size<256&&!samples.has(auditId(tab,col,row)))add(tab,col,row);
    }
    for(const [key,old] of left){
      if(++visited%4096===0)yield;
      check(key,old,right.get(key));
    }
    for(const [key,next] of right){
      if(++visited%4096===0)yield;
      if(!left.has(key))check(key,null,next);
    }
  }
  // Include a small preview of the actual output so a successful
  // recalculation alone cannot stand in for a business check.
  const result=[];
  for(let row=t;row<=Math.min(d,t+3);row++){
    const line=[];
    for(let col=l;col<=Math.min(r,l+4);col++)line.push(agentValue({i,x:col,y:row},test));
    result.push(line);
  }
  return {cleared,changed,samples:[...samples.values()],result};
}
async function previewSpillMove(origin,destination,signal,guard,progress){
  const ticket=agentRevision();
  const steps=steps=>runAgentSteps(steps,ticket,signal,guard);
  requireAgentRevision(ticket,signal,guard);
  progress('Checking space and references…');
  const plan=await steps(spillMovePlan(origin,destination));
  requireAgentRevision(ticket,signal,guard);
  const copy=cloneWithSnapshots(book);
  progress('Checking the original calculation…');
  const control=await agentWorkerModel(ticket,copy,signal,guard,null,'Check current spill');
  agentRequire(sameAgentResults(model,control),'The calculation is unstable. Recalculate before previewing a move.');
  writeSpillMove(copy,plan);
  progress('Calculating the move on a copy…');
  const test=await agentWorkerModel(ticket,copy,signal,guard,null,'Preview spill move');
  const report=await steps(spillMoveResults(plan,test));
  requireAgentRevision(ticket,signal,guard);
  return {...ticket,plan,destination,test,report};
}
async function applySpillMove(review,signal,guard){
  requireAgentRevision(review,signal,guard);
  const plan=await runAgentSteps(spillMovePlan(review.plan.origin,review.destination),review,signal,guard);
  agentRequire(sameAgentData(plan,review.plan),spillMoved);
  const copy=cloneWithSnapshots(book),passes=[];
  writeSpillMove(copy,plan);
  const final=await agentWorkerModel(review,copy,signal,guard,passes,'Verify spill move');
  requireAgentRevision(review,signal,guard);
  agentRequire(sameAgentResults(final,review.test),spillMoved);
  // As with a saved source review, keep the commit synchronous and bind
  // every worker response to the exact request produced by the live edit.
  change(()=>writeSpillMove(book,plan),false,null,()=>{
    agentRequire(!passes.length&&sameAgentResults(model,review.test),'The result differed from the preview. The move was rolled back.');
  },review.now,(source,now)=>{
    const pass=passes.shift();
    agentRequire(pass&&pass.source===source&&pass.now===now&&now===review.now,spillMoved);
    return pass.output;
  });
}
