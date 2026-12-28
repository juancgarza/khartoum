'use strict';
// The types passed to Blood are shared with Power Query and column profiles.
// Analyze the full visible selection or report a limit. A sample can give
// a very different winner, particularly when the sheet is sorted.
const analysisOps=Object.freeze({sum:'Sum',average:'Average',min:'Minimum',max:'Maximum',median:'Median',rows:'Row count'});
const analysisPeriods=Object.freeze({exact:'As entered',day:'Day',month:'Month',quarter:'Quarter',year:'Year'});
const analysisOrders=Object.freeze({desc:'Largest first',asc:'Smallest first',label:'Group order',source:'First seen'});
function analysisSnapshot(input){
  if(!input.available)throw Error('Choose at least one visible data row below a heading.');
  if(input.available>input.capacity)throw Error('Analyze a smaller range. Totals require all visible rows, up to 50,000 rows and 250,000 cells.');
  const data=input.read(input.available);
  if(data.rows.length!==input.available)throw Error('The selection changed. Select the data again.');
  return {...data,input};
}
function analysisField(columns,text){
  const key=value=>value.normalize('NFC').toUpperCase().trim();
  const matches=columns.filter(name=>key(name)===key(text));
  if(matches.length!==1)throw Error('Use one visible column name exactly as it appears in the header.');
  return matches[0];
}
function analysisWhere(frame,field,value){
  const fieldName=analysisField(frame.columns,field);
  if(typeof value!=='string'||!/^\d{4}-\d\d-\d\d(?: |$)|^\d+:\d\d/.test(value))return transformLiteral(value);
  const i=frame.columns.indexOf(fieldName),found=new Set();
  for(let j=i;j<frame.cells.length;j+=frame.columns.length){
    const raw=frame.cells[j];
    if(raw==='s'+value)return raw;
    if(/^[dt]/.test(raw)&&transformText(raw)===value)found.add(raw);
  }
  if(found.size>1)throw Error('Choose a more precise date or time to filter.');
  return found.size?found.values().next().value:transformLiteral(value);
}
function analysisPlan(frame,{field,by,aggregate='sum',order='desc',period='exact',where,offset=0,limit=12}){
  const named=text=>analysisField(frame.columns,text);
  if(aggregate==='rows'?!!field:!field)throw Error('Choose a numeric field or count rows.');
  if(!by&&period!=='exact')throw Error('Choose a date field to group by.');
  return {frame,aggregate,field:field?named(field):'',by:by?named(by):'',period,order,limit,offset,
    filter_field:where?named(where.field):'',filter_value:where?analysisWhere(frame,where.field,where.equals):''};
}
function analysisCalculate(plan){
  const data=JSON.stringify(plan);
  if(new TextEncoder().encode(data).length>32*1024*1024)throw Error('Use less than 32 MiB for one analysis.');
  const {memory,blood_alloc,blood_free,analyze_data:calculate_workbook}=engine;
  return JSON.parse(runBloodWorkbook({memory,blood_alloc,blood_free,calculate_workbook},data,0));
}
function analysisMeasure(plan){
  return plan.aggregate==='rows'?analysisOps.rows:analysisOps[plan.aggregate]+' of '+plan.field;
}
function analysisGroupName(plan){
  return plan.period==='exact'?plan.by:plan.by+' ('+analysisPeriods[plan.period]+')';
}
function analysisTitle(plan){
  let title=analysisMeasure(plan);
  if(plan.by)title+=' by '+analysisGroupName(plan);
  if(plan.filter_field)title+=' · '+plan.filter_field+' = '+(transformText(plan.filter_value)||'(blank)');
  return title;
}
function analysisNumber(value){
  if(!value)return null;
  const n=+value.slice(1);
  if(value[0]!=='n'||!Number.isFinite(n))throw Error('Check the numeric inputs.');
  return n;
}
function analysisGroupText(plan,raw){
  return !plan.by?'All rows':!raw?'(blank)':transformText(raw);
}
function analysisInputForAgent(scope,{table,range}){
  agentRequire(!!table!==!!range,'Use either a table name or a range including the header row.');
  let i,area,selected;
  if(table){
    const source=tableByName(table);
    agentRequire(source&&scope.tabs().includes(source.i),'Choose a table in a permitted worksheet.');
    i=source.i;selected=source.table;area=selected.range;
  }else ({i,range:area}=scope.area(range));
  agentRequire(area[2]-area[0]<64,'Analyze up to 64 columns at a time.');
  agentRequire(!!selected||area[3]>area[1],'Include the header and data rows in the range.');
  let snapshot;
  try{snapshot=analysisSnapshot(profileSheetSource(i,area,{table:selected,calc:scope.calc}))}
  catch{throw new WorkbookToolError('Select a range with headings and accessible rows. Use at most 50,000 rows and 250,000 cells.')}
  for(const y of snapshot.rows)for(const x of snapshot.input.xs)
    agentRequire(scope.visible(i,x,y),'The selection contains a restricted cell.');
  return snapshot;
}
function agentSummarize(scope,args){
  const data=analysisInputForAgent(scope,args);
  const {i,columns,xs,title}=data.input;
  let report,plan,question;
  if(args.question){
    agentRequire(Object.keys(args).every(k=>['table','range','question','offset'].includes(k)),
      'Use one question or explicit calculation fields.');
    try{
      question=analysisParse(args.question,data.frame,profileColumns(data.frame,true).map(profileType));
    }catch{
      throw new WorkbookToolError('Use a question with visible column names, such as Amount by Region or Rows by month of Date.');
    }
  }
  const calculation=question?{...question,offset:args.offset||0}:args;
  try{
    plan=analysisPlan(data.frame,calculation);
    report=analysisCalculate(plan);
  }catch(error){
    // Return only constant diagnostics, never arbitrary source headings.
    if(/^(?:Choose (?:a numeric|a date|one numeric|a column of dates)|Use one visible column name|Fix the errors in the |The result exceeds)/.test(error.message))
      throw new WorkbookToolError(error.message);
    throw new WorkbookToolError('Unable to summarize these fields. Check the columns, types and range.');
  }
  const x=xs[Math.max(0,columns.indexOf(plan.field||plan.by))];
  const first=row=>agentAddress(i,x,data.rows[row-1]);
  const items=report.items.map(g=>{
    const label=analysisGroupText(plan,g.label);
    return {label:agentText(label),...(label.length>160?{clipped:true}:{}),
      kind:!plan.by?'all':({s:'text',d:'date',t:'time',b:'boolean',n:'number'})[g.label[0]]||'blank',
      value:analysisNumber(g.value),rows:g.members.length,used:g.used,first:first(g.members[0]),
      ...(g.share?{share:analysisNumber(g.share)}:{}),...(g.outlier?{outlier:g.outlier}:{}),
      ...(g.rank?{rank:g.rank,tied:g.tied}:{})};
  });
  const end=plan.offset+items.length;
  return {source:title,sheet:book.sheets[i].name,measure:analysisMeasure(plan),by:analysisGroupName(plan)||null,
    ...(question?{calculation}:{}),
    order:plan.order,visibleRows:data.rows.length,matched:report.matched,used:report.used,total:analysisNumber(report.total),
    ...(report.trend?{trend:report.trend}:{}),
    ...(report.q1?{q1:analysisNumber(report.q1),q3:analysisNumber(report.q3),outliers:report.outliers}:{}),
    groups:report.groups,items,next:end<report.groups?end:null};
}
