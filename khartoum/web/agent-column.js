'use strict';
// Only Blood can produce the expression in a column plan. The same path
// prepares a fresh preview from either a worksheet action or a tool call.
const columnPlanType='khartoum.calculated-column/v1';
function agentColumnTable(scope,name){
  const entry=tableByName(name);
  const noTable='Choose a visible table in a granted worksheet.';
  agentRequire(entry&&scope.tabs().includes(entry.i),noTable);
  const {i,table}=entry,s=book.sheets[i],[l,t,r,d]=table.range;
  const [ ,top,,bottom]=tableBody(table),rows=bottom-top+1;
  agentRequire(!sheetProtected(s)&&!s.workbookSource&&!table.queryName&&table.header!==false,
    'Choose a local, unprotected table with visible column headings.');
  agentRequire(rows>0&&rows<=50000&&r+1<maxCols&&(r-l+2)*(d-t+1)<=blockLimit,
    'Use 1 to 50,000 data rows with room for another column and up to 250,000 cells after the change.');
  agentRequire(scope.visibleRange(auditId(i,l,t),auditId(i,r+1,d)),
    'Show all table rows, columns and the next column before adding a calculation.');
  const x=r+1,target=[x,t,x,d];
  const space='Make space immediately to the right of the table. No cells will be overwritten.';
  try{checkTableRange(s,target,table)}catch{throw new WorkbookToolError(space)}
  agentRequire(!sheetPivots(s).some(p=>overlap(p.range,target))&&!s.validations?.some(v=>overlap(v.range,target)),space);
  for(let y=t;y<=d;y++){
    const address=ref(x,y),style=sheetCellStyle(s,x,y);
    agentRequire(!s.rows[y]?.[x]&&!model.getCell(i,y+1,x+1)?.type&&
      model.getCellArrayStructure(i,y+1,x+1)==='SingleCell'&&!style.choices?.length&&!style.checkbox&&
      !s.pictures?.[address]&&!s.runs?.[address]&&!s.readings?.[address]&&!s.notes?.[address]&&
      !s.threads?.[address]&&!s.links?.[address],space);
  }
  return {i,s,table,x,top,bottom,rows,target};
}
function agentColumnFields({i,table,top,bottom},args){
  const {left,right,value,name,operation,total}=args;
  if(operation==='round')agentRequire(!right&&value===undefined&&args.digits!==undefined,
    'Choose a field and decimal places. Leave the second field and constant empty.');
  else agentRequire(!!right!==(value!==undefined)&&!(operation==='days_between'&&!right),
    'Give one second field or a single number. Days between requires two date fields.');
  agentRequire(!total||table.totals,'Enable the table’s totals row before choosing a subtotal.');
  const key=name=>name.normalize('NFC').toUpperCase();
  const seen=new Set();
  for(const {name} of table.columns){
    agentRequire(!seen.has(key(name)),'Resolve duplicate table headings before adding a calculation.');
    seen.add(key(name));
  }
  agentRequire(!seen.has(key(name)),'Give the calculated column a new heading.');
  const fields=[left,...(right?[right]:[])].map(text=>{
    const index=table.columns.findIndex(col=>col.name===text);
    agentRequire(index>=0,'Use the exact name of a visible field in this table.');
    return table.range[0]+index;
  });
  const dates=operation==='days_between';
  let blanks=0;
  const stamp=columnChangeStamp();
  for(let y=top;y<=bottom;y++)for(const x of fields){
    const typed=transformCell(book,model,i,x,y);
    if(!typed&&!dates)blanks++;
    else agentRequire(typed[0]===(dates?'d':'n')&&Number.isFinite(+typed.slice(1)),dates?
      'Use two complete date columns, with end dates on the left and start dates on the right.':
      'Use numeric columns without text, dates, logical values or errors.');
    stamp.add(typed);
  }
  agentRequire(blanks<(bottom-top+1)*fields.length,'Choose fields containing numbers.');
  return {fields,blanks,stamp:stamp.value()};
}
// Ordered checksums catch accidental changes, including offsetting edits.
// These aren't credentials. Always regenerate the operation from scratch.
function columnChangeStamp(){
  let n=2166136261;
  function add(text){
    n=Math.imul(n^text.length,16777619);
    for(let j=0;j<text.length;j++)n=Math.imul(n^text.charCodeAt(j),16777619);
  }
  return {add,value:()=>(n>>>0).toString(16).padStart(8,'0')};
}
function agentColumnExpressions(args){
  const {name,left,right='',operation,digits=-1,total=''}=args;
  try{
    return agentTableCalculate(engine.column_expressions,
      {name,operation,left,right,value:args.value===undefined?'':String(args.value),digits,total});
  }catch{
    throw new WorkbookToolError('Use plain headings, a supported operation and one field or finite number.');
  }
}
function writeAgentColumn(trial){
  const {i,x,top,bottom,request,expression,format}=trial;
  const s=book.sheets[i],t=s.tables.find(t=>t.name===request.table);
  agentRequire(t.range[2]+1===x,'The destination changed. Preview this column again.');
  const column={name:request.name,formula:expression.formula};
  if(request.total)column.total=request.total;
  t.columns.push(column);t.range[2]=x;resizeSortState(t);
  // Carry the table's visual style into otherwise unformatted cells.
  // Never inherit a neighboring input rule, checkbox or protection flag.
  for(let y=t.range[1];y<=t.range[3];y++){
    const dest=ref(x,y),left=s.styles[ref(x-1,y)];
    if(!s.styles[dest]&&left){
      const visual=selectStyleParts(left,['Alignment','Font','Fill','Border']);
      if(Object.keys(visual).length)Object.assign(editCellStyle(s,x,y),visual);
    }
  }
  put(s,x,t.range[1],excelLiteral(column.name));
  function write(y,formula){
    put(s,x,y,formula);
    const st=editCellStyle(s,x,y);
    st.format=format;delete st.numFmt;delete st.decimals;
    if(format==='number'||format==='currency')st.decimals=request.digits??2;
  }
  for(let y=top;y<=bottom;y++)write(y,column.formula);
  if(expression.subtotal)write(t.range[3],expression.subtotal);
}
function agentColumnTrial(scope,args){
  agentRequire(scope.formulas,'Grant formula access before proposing a calculated column.');
  agentCheckCalc();
  const target=agentColumnTable(scope,args.table);
  const {table,i,x,top,bottom,rows}=target;
  const {fields,blanks,stamp}=agentColumnFields(target,args);
  const expression=agentColumnExpressions(args);
  agentRequire(new TextEncoder().encode(expression.formula).length*rows<=16*1024*1024,
    'Use shorter headings or fewer rows for the calculated column.');
  const {watch=[],...column}=args,watched=agentWatch(scope,watch);
  const request={...column,table:table.name},format=args.format||(expression.percent?'percent':'general');
  const trial={i,x,top,bottom,rows,fields,request,expression,format};
  const copy=cloneWithSnapshots(book),now=model.lastCalculation;
  const test=withAgentWorkbook(copy,model,()=>{
    writeAgentColumn(trial);
    const next=tableAt(x,top,copy.sheets[i]);
    validateTable(copy.sheets[i],next,copy);
    return freshModel(null,now);
  });
  for(const tab of scope.tabs()){
    const a=model.filteredRows[tab],b=test.filteredRows[tab];
    agentRequire(a.size===b.size&&[...a].every(y=>b.has(y)),
      'This column changes which rows are visible. Remove filters before previewing it.');
  }
  let errors=0,firstError;
  const results=columnChangeStamp();
  for(let y=top;y<=bottom;y++){
    const c=test.getCell(i,y+1,x+1);
    agentRequire(c?.type===1||c?.type===16&&['#DIV/0!','#NUM!'].includes(c.text),
      'The new formula could not calculate safely in every row. Check the fields and table dependencies.');
    if(c.type===16){errors++;firstError??=agentAddress(i,x,y)}
    results.add(c.type+' '+c.text);
  }
  const end=bottom+Number(!!expression.subtotal);
  const subtotal=expression.subtotal?test.getCell(i,end+1,x+1):null;
  if(subtotal)results.add(subtotal.type+' '+subtotal.text);
  const outputs=agentWatchedResults(scope,test,watched);
  for(const [j,p] of watched.entries())if(p.i===i&&p.x===x&&p.y>=top&&p.y<=end){
    outputs[j].after=withAgentWorkbook(copy,test,()=>agentValue(p));
  }
  return {...trial,copy,test,outputs,blanks,errors,firstError,sourceStamp:stamp,resultStamp:results.value(),
    destination:agentAddress(i,x,top-1)+':'+ref(x,table.range[3]),count:rows+1+Number(!!subtotal)};
}
function agentColumnPlan(trial){
  const {i,request,destination,rows,expression,format,blanks,errors,sourceStamp,resultStamp}=trial;
  const scalar=({type,value})=>({type,value});
  return {format:columnPlanType,workbook:book.name,sheet:book.sheets[i].name,request,destination,rows,
    display:format,formula:expression.formula,...(expression.subtotal?{subtotal:expression.subtotal}:{}),
    blanks,errors,sourceStamp,resultStamp,
    watch:trial.outputs.map(({address,before,after})=>({address,from:scalar(before),to:scalar(after)}))};
}
function agentColumnRows(trial,offset,limit){
  const {i,top,bottom,x,fields,copy,test}=trial,items=[];
  const stop=Math.min(bottom+1,top+offset+limit);
  for(let y=top+offset;y<stop;y++){
    items.push({address:agentAddress(i,x,y),row:y+1,inputs:fields.map(col=>agentValue({i,x:col,y}))});
  }
  withAgentWorkbook(copy,test,()=>{
    for(const item of items)item.result=agentValue({i,x,y:item.row-1});
  });
  return items;
}
function agentPreviewColumn(scope,args){
  const trial=agentColumnTrial(scope,args),proposal=agentColumnPlan(trial);
  const {rows,blanks,outputs,errors,firstError,destination,expression,request}=trial;
  const preview=agentColumnRows(trial,0,6);
  const notes=agentWarnings(scope);
  if(blanks)notes.push('Arithmetic uses zero for blank numeric inputs.');
  if(errors)notes.push('Some new cells return Excel errors. Review the denominators and numeric ranges.');
  return {proposal,table:request.table,name:request.name,destination,formula:expression.formula,rows,blanks,errors,
    ...(firstError?{firstError}:{}),preview,outputs,...agentDiff(scope,trial.test),notes};
}

// A rule about the proposed field cannot pass before the field exists.
// Mark that condition explicitly. Still run every original field rule
// against the unchanged table and keep its original rule number.
function agentMissingColumnRules(scope,args,pending){
  const indices=[],rules=[];
  for(const [j,row] of args.rules.entries()){
    if([row.field,row.left,row.right].some(name=>name?.normalize('NFC').toUpperCase()===pending.name.normalize('NFC').toUpperCase()))continue;
    indices.push(j);rules.push(row);
  }
  const missing=args.rules.length-rules.length;
  if(!missing)return;
  let original;
  if(rules.length)original=agentCheckTable({...scope,pendingColumn:null},{...args,rules});
  else{
    const data=agentTableSource(scope,args);
    original={source:data.input.title,sheet:book.sheets[data.input.i].name,rows:data.rows.length,omittedRows:data.input.hidden,
      visibleOnly:!!args.visibleOnly,passed:0,failed:0,affected:0,total:0,items:[],next:null};
  }
  const results=args.rules.map(row=>({...row,missing:true,passed:false}));
  indices.forEach((j,n)=>results[j]=original.rules[n]);
  return {...original,checked:results.length,failed:original.failed+missing,ok:false,missing,rules:results,
    items:original.items.map(item=>({...item,rule:indices[item.rule-1]+1}))};
}
