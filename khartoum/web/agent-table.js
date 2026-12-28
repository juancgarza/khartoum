'use strict';
// Rules are data. Resolve fields against the visible header on every call.
// A reordered column is fine. A missing, repeated or inaccessible field
// must stop the check instead of changing its meaning.
const agentTableRules=Object.freeze({
  present:'Required',unique:'Unique and required',no_error:'No Excel error',number:'Number',whole:'Whole number',
  text:'Text',date:'Date',time:'Time',boolean:'Logical value',formula:'Formula without errors',
  minimum:'At least',maximum:'At most',equals:'Equals column',sum:'Sum of',difference:'Difference of',product:'Product of'
});
function agentRuleKind(rule){
  const two=['sum','product','difference'].includes(rule);
  return {two,compare:two||rule==='equals',bound:rule==='minimum'||rule==='maximum'};
}
function agentValidateTable({table,range,rules}){
  agentRequire(!!table!==!!range,'Use one table or a range with a header row.');
  for(const [i,row] of rules.entries()){
    const {two,compare,bound}=agentRuleKind(row.rule);
    agentRequire(two===!!row.right&&compare===!!row.left&&bound===(row.value!==undefined)&&
      (compare||row.tolerance===undefined),'Check the arguments for table rule '+(i+1)+'.');
  }
}
function agentTableSource(scope,args){
  const calc=scope.calc||model;
  agentRequire(!calc.pendingCalculation?.size,'Recalculate the workbook before checking a table.');
  const data=analysisInputForAgent(scope,args);
  const {i,range,table,xs,hidden,columns}=data.input;
  if(!table||table.header!==false){
    const names=new Set(),y=range[1];
    for(const [j,x] of xs.entries()){
      agentRequire(scope.visible(i,x,y),'Use visible column headings for table checks.');
      const entry=table?table.columns[x-range[0]].name:calc.getCell(i,y+1,x+1)?.text;
      const header=entry?.trim(),key=header?.normalize('NFC').toUpperCase();
      agentRequire(header&&header===columns[j]&&!names.has(key)&&header.length<=255,
        'Give each visible column a distinct, nonempty heading of at most 255 characters.');
      names.add(key);
    }
  }
  agentRequire(!hidden||args.visibleOnly,'This source has hidden or filtered rows. Show all rows or choose visible rows only.');
  return data;
}
function agentTablePlan(data,args,calc=model){
  const {columns}=data.input;
  function named(field){
    try{return analysisField(columns,field)}
    catch{throw new WorkbookToolError('Use one visible, unambiguous column heading for each rule.')}
  }
  const rules=args.rules.map(({field,rule,left,right,value,tolerance})=>({
    field:named(field),rule,...(left?{left:named(left)}:{}),...(right?{right:named(right)}:{}),
    ...(value===undefined?{}:{bound:String(value)}),...(tolerance===undefined?{}:{tolerance:String(tolerance)})
  }));
  const formulas=rules.some(item=>item.rule==='formula')?agentTableFlags(data,calc):'';
  return {frame:data.frame,rules,formulas,offset:args.offset||0,limit:args.limit||12};
}
function agentTableFlags({frame,rows,input:{i,xs}},calc=model){
  const flags=new Uint8Array(frame.cells.length);
  let k=0;
  for(const y of rows)for(const x of xs)
    flags[k++]=calc.getCellContent(i,y+1,x+1).startsWith('=')?49:48;
  return new TextDecoder().decode(flags);
}
function agentTableCalculate(calculate_workbook,request,now=0){
  const raw=JSON.stringify(request);
  agentRequire(new TextEncoder().encode(raw).length<=32*1024*1024,'Use less than 32 MiB for a table check.');
  const {memory,blood_alloc,blood_free}=engine;
  return JSON.parse(runBloodWorkbook({memory,blood_alloc,blood_free,calculate_workbook},raw,now));
}
function agentSuggestTable(scope,args){
  return agentTableHints(agentTableSource(scope,args),args);
}
function agentTableHints(data,args){
  const {i,xs,title,columns,hidden}=data.input;
  const hints=agentTableCalculate(engine.suggest_table,{frame:data.frame,formulas:agentTableFlags(data)});
  const rows=data.rows.length;
  // Show counterexamples first so an operator can inspect the exceptions.
  hints.sort((a,b)=>Number(!a.first)-Number(!b.first));
  const page=agentPage(hints,args);
  const items=page.items.map(({field,rule,left,right,tolerance,matched,first})=>({
    condition:{field:columns[field-1],rule,...(left?{left:columns[left-1],right:columns[right-1],tolerance:+tolerance}:{})},
    matched,exceptions:rows-matched,first:first?agentAddress(i,xs[field-1],data.rows[first-1]):null
  }));
  return {source:title,sheet:book.sheets[i].name,rows,visibleOnly:!!args.visibleOnly,omittedRows:hidden,...page,items,
    note:'Suggestions only. Review these patterns before making them checks.'};
}
function agentCheckTable(scope,args){
  agentValidateTable(args);
  const pending=scope.pendingColumn;
  if(pending&&args.table?.toUpperCase()===pending.table.toUpperCase()){
    const missing=agentMissingColumnRules(scope,args,pending);
    if(missing)return missing;
  }
  const data=agentTableSource(scope,args),request=agentTablePlan(data,args,scope.calc);
  const {i,xs,title,columns,hidden}=data.input;
  const result=agentTableCalculate(engine.check_table,request);
  const {count,rows,affected,total}=result;
  const rules=args.rules.map((row,j)=>({...row,failedRows:count[j],passed:!count[j]}));
  const checked=rules.length,failed=rules.filter(item=>!item.passed).length;
  // Only return coordinates. Reading the actual values is a separate tool.
  const items=result.items.map(({rule,row})=>{
    const source=request.rules[rule-1];
    const addr=name=>agentAddress(i,xs[columns.indexOf(name)],data.rows[row-1]);
    return {rule,address:addr(source.field),reads:[source.left,source.right].filter(Boolean).map(addr)};
  });
  const next=request.offset+items.length;
  return {source:title,sheet:book.sheets[i].name,rows,visibleOnly:!!args.visibleOnly,omittedRows:hidden,
    checked,passed:checked-failed,failed,ok:failed===0,affected,total,rules,items,next:next<total?next:null};
}
