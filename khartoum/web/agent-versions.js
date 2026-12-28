'use strict';
// Match two source projections entirely in Blood. A tool sees positions and
// counts only. Values and formulas stay in the local comparison dialog.
const revisionLabels={
  same:'Unchanged',changed:'Changed',added:'Added',removed:'Removed',duplicate:'Duplicate ID',invalid_key:'Invalid ID'
};
function validateRevision(args){
  const {before,after}=args;
  for(const spec of [before,after]){
    agentRequire(!!spec.table!==!!spec.range,'Choose exactly one named table or headed range on each side.');
    agentRecordNames([...spec.keys,...spec.fields]);
  }
  agentRequire(before.keys.length===after.keys.length&&before.fields.length===after.fields.length,
    'Match the same number of keys and fields in the same order.');
}
// Load a reference as data only. Bind it synchronously while projecting the
// requested rows, then restore the open workbook even when a check fails.
function readWorkbookData(bytes,kind,name){
  if(!['xlsx','khartoum'].includes(kind))throw Error('Expected one workbook.');
  if(bytes.length>64*1024*1024)throw Error('Select a file up to 64 MiB.');
  const source=kind==='xlsx'?fromExcel(new Uint8Array(bytes),name,true):
    JSON.parse(new TextDecoder('utf-8',{fatal:true}).decode(bytes));
  const data=validateWorkbook(decodeBook(source));
  delete data.pendingResults;
  return data;
}
function revisionWorkbook(workbook,now=model.lastCalculation){
  const calc=withAgentWorkbook(workbook,null,()=>freshModel(null,now));
  return {workbook,calc};
}
function withRevision(reference,read){
  return withAgentWorkbook(reference.workbook,reference.calc,read);
}
function revisionSource(scope,spec,formulas=false){
  agentRequire(!formulas||scope.formulas,'Allow formula access to compare formula patterns.');
  const {input,frame,rows}=agentTableSource(scope,spec);
  const {i,columns,xs,title}=input,calc=scope.calc||model;
  agentRequire(rows.length,'Choose at least one data row in each version.');
  const resolve=field=>{
    try{return analysisField(columns,field)}
    catch{throw new WorkbookToolError('Use accessible headings from each table. Check the selected keys and fields.')}
  };
  const keys=spec.keys.map(resolve),fields=spec.fields.map(resolve);
  const selected=[...keys,...fields],positions=selected.map(f=>columns.indexOf(f));
  const indices=positions.map(j=>xs[j]);
  const cells=[],expressions=[],original=[];
  for(const [r,y] of rows.entries()){
    for(const [j,col] of positions.entries()){
      cells.push(frame.cells[r*columns.length+col]);
      if(formulas){
        const x=indices[j],text=calc.getCellContent(i,y+1,x+1),formula=text.startsWith('=')?text:'';
        expressions.push(formula?formulaR1C1(formula,x,y):'');
        original.push(formula);
      }
    }
  }
  const info={source:title,sheet:book.sheets[i].name,keys,fields,rows:rows.length};
  const plan={frame:{columns:selected,cells},keys,fields,...(formulas?{formulas:expressions}:{})};
  return {info,plan,original,i,indices,rows};
}
function revisionCompare(before,after,args){
  const {tolerance=0,formulas=false,attached=false}=args;
  const request={before:before.plan,after:after.plan,tolerance:String(tolerance)};
  const report=agentTableCalculate(engine.compare_records,request);
  const {groups,moved,cells}=report,checked=groups.length,passed=report.same;
  const counts=Object.fromEntries(Object.keys(revisionLabels).map(k=>[k,report[k]]));
  const summary={before:before.info,after:after.info,attached,tolerance,formulas,counts,moved,
    cells,valueChanges:report.values,formulaChanges:report.formulas,checked,passed,failed:checked-passed,ok:passed===checked};
  return {summary,groups,before,after};
}
function revisionIndex(source,row,position){
  return (row-1)*source.indices.length+position;
}
function revisionCell(source,row,position){
  return source.plan.frame.cells[revisionIndex(source,row,position)];
}
function revisionAddress(source,row,position=0){
  return quoteSheet(source.info.sheet)+'!'+ref(source.indices[position],source.rows[row-1]);
}
function revisionMoved(group){
  return group.before.length===1&&group.after.length===1&&group.before[0]!==group.after[0];
}
function revisionChosen(group,status){
  switch(status){
    case 'all':return true;
    case 'moved':return revisionMoved(group);
    case 'issues':return group.status!=='same';
    default:return group.status===status;
  }
}
function revisionItem(data,j){
  const g=data.groups[j];
  const member=side=>{
    const source=data[side],rows=g[side];
    return {count:rows.length,first:rows.length?revisionAddress(source,rows[0],Math.max(0,g.bad_key-1)):null};
  };
  const before=member('before'),after=member('after');
  return {group:j+1,status:g.status,address:after.first||before.first,side:after.first?'after':'before',before,after,
    moved:revisionMoved(g),values:g.values,formulas:g.formulas,...(g.bad_key?{invalidKey:g.bad_key}:{})};
}
function agentCompareRecords(scope,args,reference,grant){
  validateRevision(args);
  agentRequire(!args.attached||reference,'This comparison needs a reference workbook selected by the operator.');
  const current={...scope,formulas:grant.formulas};
  const before=args.attached?withRevision(reference,()=>revisionSource(agentScope(grant),args.before,args.formulas)):
    revisionSource(current,args.before,args.formulas);
  const after=revisionSource(current,args.after,args.formulas);
  const data=revisionCompare(before,after,args);
  const indices=[];
  for(const [i,g] of data.groups.entries())if(revisionChosen(g,args.status||'issues'))indices.push(i);
  const page=agentPage(indices,args);
  return {...data.summary,...page,items:page.items.map(i=>revisionItem(data,i)),
    note:'Field numbers refer to the requested field order, starting at 1. A moved row alone passes. Repeated or invalid IDs need review.'};
}
