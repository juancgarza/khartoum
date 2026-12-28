'use strict';
// Replayable reads follow typed keys. A proposal additionally pins the
// resolved sheet, row, input, key columns and outputs for human review.
const recordPlanType='khartoum.record/v1';
function agentRecordKey(value){
  if(value&&typeof value==='object'){
    const date=value.date;
    agentRequire(/^\d{4}-\d\d-\d\d$/.test(date)&&+date.slice(0,4)>=1900&&Number.isFinite(excelDate(date,false)),
      'Use a date such as 2026-07-03 without a time.');
    return 'd'+excelDate(date,false);
  }
  if(typeof value==='string')agentRequire(value.trim()&&!/[\0\ud800-\udfff]/u.test(value),
    'Provide a nonblank key with valid text.');
  return transformLiteral(value);
}
function agentRecordNames(names){
  const normalized=names.map(name=>name.trim().normalize('NFC').toUpperCase());
  agentRequire(normalized.every(Boolean)&&new Set(normalized).size===names.length,
    'Use each column only once in a list of fields.');
}
function agentValidateRecord({keys,fields}){
  agentRecordNames(keys.map(k=>k.field));
  if(fields)agentRecordNames(fields);
  return keys.map(k=>agentRecordKey(k.equals));
}
function agentRecordLookup(scope,args){
  const key=agentValidateRecord(args),{input,frame,rows}=agentTableSource(scope,{table:args.table});
  const {columns,xs,i}=input;
  function index(field){
    try{return columns.indexOf(analysisField(columns,field))}
    catch{throw new WorkbookToolError('Choose a visible column in this table.')}
  }
  const indices=args.keys.map(k=>index(k.field));
  // Limit the data sent to the locator to the columns needed for its
  // decision. No formula text, comparisons against clipped labels or SQL.
  const cells=[];
  for(let y=0;y<rows.length;y++)for(const j of indices)cells.push(frame.cells[y*columns.length+j]);
  const request={frame:{columns:indices.map(j=>columns[j]),cells},key};
  const {matches,row}=agentTableCalculate(engine.locate_record,request);
  const y=matches===1?rows[row-1]:null;
  const status=matches===1?'unique':matches?'ambiguous':'missing';
  function field(name){
    const j=index(name);
    return {field:columns[j],address:y==null?null:agentAddress(i,xs[j],y)};
  }
  const info={table:input.table.name,sheet:book.sheets[i].name,status,matches,row:y==null?null:y+1,
    keyFields:args.keys.map(k=>field(k.field))};
  return {info,field};
}
function agentUniqueRecord(scope,args){
  const hit=agentRecordLookup(scope,args);
  agentRequire(hit.info.matches===1,hit.info.matches?
    'More than one record matches. Add another key field.':'No record matches the exact typed key. Prefer a fixed ID to a rounded formula result.');
  return hit;
}
function agentReadRecord(scope,args){
  const {info,field}=agentUniqueRecord(scope,args);
  const cells=args.fields.map(name=>{
    const item=field(name);
    return {...item,...agentCell(scope,scope.point(item.address))};
  });
  return {...info,cells};
}
function agentExplainRecord(scope,args){
  const {info,field}=agentUniqueRecord(scope,args);
  const point=field(args.field);
  return {record:info,field:point.field,...agentExplain(scope,{address:point.address,limit:args.limit,offset:args.offset})};
}
function agentCheckRecord(scope,args){
  for(const check of args.checks)agentCheckRule(check);
  const {info,field}=agentRecordLookup(scope,args);
  const checks=args.checks.map(check=>({...check,...field(check.field)}));
  if(info.matches!==1){
    const checked=checks.length;
    return {...info,checked,passed:0,failed:checked,ok:false,items:checks.map(check=>({...check,passed:false}))};
  }
  return {...info,...agentCheckCells(scope,{checks})};
}
function agentRecordTrial(scope,args){
  const {info,field}=agentUniqueRecord(scope,args);
  const {goal,output,value,watch=[]}=args;
  const seek=goal!==undefined;
  agentRequire(seek?output!==undefined&&value===undefined:
    output===undefined&&value!==undefined&&watch.length,'Give value and watch fields, or a goal and an output field.');
  agentRecordNames(watch);
  const input=field(args.input);
  agentRequire(!info.keyFields.some(k=>k.address===input.address),'Choose an input outside the record key.');
  const columns=watch.map(field),points=columns.map(item=>item.address);
  const trial=seek?agentGoalTrial(scope,{input:input.address,output:field(output).address,goal,watch:points}):
    agentTrial(scope,[{address:input.address,value}],agentWatch(scope,points));
  agentRequire(trial.outputs.length<=8,'Watch at most eight fields including the target.');
  // An input could change a calculated key, invalidate a different row's
  // key, or change visibility. Scan the recalculated copy again.
  const after=agentRecordLookup({...scope,calc:trial.test},args);
  agentRequire(sameAgentData(info,after.info),'This change would alter the matching record. Choose a stable key.');
  return {...trial,record:info,request:structuredClone(args)};
}
function agentRecordPlan(trial){
  return {...agentProposal(trial),format:recordPlanType,request:trial.request,record:trial.record};
}
function agentPreviewRecord(scope,args){
  const trial=agentRecordTrial(scope,args),summary=agentSummary(scope,trial);
  return {...summary,record:trial.record,proposal:summary.proposal?agentRecordPlan(trial):null};
}
