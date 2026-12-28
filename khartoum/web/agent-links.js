'use strict';
// Only inspect direct references in granted, visible worksheet formulas.
// Names, validation and other auxiliary formulas are outside this check.
// The inventory never parses the embedded copy of a source workbook.
function* visibleWorkbookLinks(scope,args,preview=false){
  const calc=scope.calc||model,tabs=scope.tabs(args.sheet),records=[];
  let n=0;
  for(const i of tabs){
    for(const [key,text] of calc.inputs[i]){
      if(++n%4096===0)yield;
      if(!text.startsWith('=')||!/\[\d+\]/.test(text))continue;
      const x=key%maxCols,y=Math.floor(key/maxCols);
      if(!scope.visible(i,x,y,calc))continue;
      agentRequire(records.length<blockLimit,'Choose a sheet with fewer external references.');
      records.push({i,x,y,id:auditId(i,x,y),source:{text},field:'text'});
    }
  }
  const links=yield* workbookLinkSteps(records),sites=new Map();
  for(const group of links)for(const r of group.entries){
    const prior=sites.get(r);
    sites.set(r,prior&&prior!==group.type?'mixed':group.type);
  }
  if(!preview)return {tabs,links,sites};
  // Never import values referenced only by an ineligible or hidden cell.
  const inputs=[];
  for(const r of sites.keys()){
    if(++n%2048===0)yield;
    const {i,x,y}=r,s=book.sheets[i],t=tableAt(x,y,s);
    const generated=t&&(t.queryName||!inRect(x,y,tableBody(t))||t.columns[x-t.range[0]]?.formula);
    if(sheetProtected(s)||generated||s.workbookSource||s.query||pivotAt(x,y,i)||s.pictures?.[ref(x,y)]||
      s.whatIf?.some(d=>inRect(x,y,whatIfBody(d))))continue;
    inputs.push(r);
  }
  const eligible=inputs.length===sites.size?links:yield* workbookLinkSteps(inputs);
  return {tabs,links:eligible,sites,excluded:sites.size-inputs.length};
}
function agentCheckLinks(scope,args){
  return finishWorkbookSteps(linkInventorySteps(scope,args));
}
function* linkInventorySteps(scope,args){
  const {sites,links}=yield* visibleWorkbookLinks(scope,args);
  const page=agentPage([...sites],args),failed=Number(sites.size>0);
  return {checked:1,passed:1-failed,failed,ok:!failed,files:new Set(links.map(l=>l.id)).size,
    sheets:links.filter(l=>l.type==='sheet').length,tables:links.filter(l=>l.type==='table').length,
    ...page,items:page.items.map(([r,kind])=>({address:agentAddress(r.i,r.x,r.y),kind})),
    note:'Checks visible cell formulas for direct external worksheet or table references. Does not inspect names, rules, queries or external files.'};
}
// Count distinct addresses when practical. A missing entry may represent
// a true blank or an incomplete cache. A large range stays unverified.
function savedLinkCoverage(link,snapshot,budget){
  const data=snapshot?.cells,points=link.points;
  const missingPoints=[...points].filter(p=>!data?.has(p)).length;
  if(!link.regions.size)return {missingPoints,unrecorded:missingPoints};
  const needed=new Set(points);
  for(const [l,t,r,d] of link.regions.values()){
    budget.slots-=(d-t+1)*(r-l+1);
    if(budget.slots<0)return {missingPoints,unrecorded:null};
    for(let y=t;y<=d;y++)for(let x=l;x<=r;x++)needed.add(ref(x,y));
  }
  return {missingPoints,unrecorded:needed.size-(data?.size||0)};
}
function* savedLinkPlan(scope,args){
  agentRequire(scope.savedLinks===true,'Allow saved workbook inputs for this preview.');
  agentCheckCalc();
  agentRequire(!book.structure?.lockStructure,'Unprotect the workbook structure before adding saved source sheets.');
  const {tabs,links,sites,excluded}=yield* visibleWorkbookLinks(scope,args,true);
  agentRequire(links.length<=128,'Review at most 128 linked worksheets and tables at a time. Choose one worksheet.');
  const documents=new Map(),budget={slots:1000000},sources=[],destinations=new Map(),records=new Set();
  const counts={linked:sites.size,excluded,sources:0,unavailable:0,tables:0,values:0,refreshErrors:0,missingPoints:0,unrecorded:0};
  for(const link of links){
    yield;
    const snapshot=savedLinkSource(link,documents);
    const coverage=link.type==='sheet'?savedLinkCoverage(link,snapshot,budget):null;
    const meta={index:sources.length+1,kind:link.type,formulas:link.entries.length,values:snapshot?.cells.size||0,
      ranges:link.regions.size,refreshError:!!snapshot?.refreshError,...coverage};
    sources.push({link,snapshot,meta});
    if(!snapshot){
      counts.unavailable++;
      if(link.type==='table')counts.tables++;
      continue;
    }
    counts.sources++;counts.values+=meta.values;
    counts.refreshErrors+=Number(meta.refreshError);
    counts.missingPoints+=meta.missingPoints;
    if(meta.unrecorded===null)counts.unrecorded=null;
    else if(counts.unrecorded!==null)counts.unrecorded+=meta.unrecorded;
    agentRequire(counts.values<=blockLimit,'Review at most 250,000 saved inputs at a time. Choose one worksheet.');
    for(const record of link.entries)records.add(record);
  }
  agentRequire(book.sheets.length+counts.sources<=maxSheets,'There is no room for these source sheets.');
  return {tabs,sources,counts,records,destinations};
}
function insertSavedSheets(plan){
  for(const entry of plan.sources){
    const {link,snapshot,meta}=entry;
    if(!snapshot)continue;
    const name=entry.destination=uniqueName('Saved source '+meta.index);
    const tab=sheet(name,[]);
    for(const [addr,text] of snapshot.cells)put(tab,...position(addr),text);
    tab.notes={A1:'Saved workbook inputs. This is a static copy, which may be incomplete or out of date. Missing entries are blank.'};
    book.sheets.push(tab);
    plan.destinations.set(workbookLinkKey(link.type,link.id,link.name),name);
  }
}
// Never keep the global workbook binding on the copy across a pause.
function* stageSavedSources(plan,copy){
  withAgentWorkbook(copy,model,()=>insertSavedSheets(plan));
  const edits=[];
  let n=0;
  for(const {i,x,y,id,source} of plan.records){
    if(++n%128===0)yield;
    const s=copy.sheets[i],original=s.rows[y]?.[x];
    agentRequire(original!=null&&inputText(original)===source.text,'Recalculate the workbook before checking saved sources.');
    const next=localLinkFormula(source.text,(type,code,name)=>plan.destinations.get(workbookLinkKey(type,code,name)));
    if(next===source.text)continue;
    edits.push({i,x,y,id,original,next});
    put(s,x,y,next);
  }
  return edits;
}
// Compare imported formula anchors only. A saved error becoming a value is
// not evidence the input was restored correctly. Count it separately.
function linkPreviewMatches(scope,tabs,test){
  const baseline=importBaselines.get(importChecks.get(book));
  if(!baseline)return null;
  const indices=new Map(tabs.map(i=>[book.sheets[i].name,i]));
  const stats={checked:0,before:0,after:0,improved:0,regressed:0,changedMismatches:0,savedErrorsToValues:0};
  const concerns=[];
  for(const [name,key,type,saved] of baseline){
    const i=indices.get(name),x=key%maxCols,y=Math.floor(key/maxCols);
    if(i==null||!scope.visible(i,x,y)||!scope.visible(i,x,y,test)||!model.inputs[i].get(key)?.startsWith('='))continue;
    const a=model.results[i].cells.get(key),b=test.results[i].cells.get(key);
    const before=sameExcelResult(type,saved,a),after=sameExcelResult(type,saved,b);
    stats.checked++;stats.before+=Number(before);stats.after+=Number(after);
    stats.improved+=Number(!before&&after);stats.regressed+=Number(before&&!after);
    if(!after&&(a?.type!==b?.type||a?.text!==b?.text)){
      stats.changedMismatches++;
      if(type===16&&b&&b.type!==16)stats.savedErrorsToValues++;
      // Only the human review gets these local values, from visible cells.
      concerns.push({id:auditId(i,x,y),type,saved});
    }
  }
  return {stats,concerns};
}
function linkPreviewChanges(scope,tabs,test,edits){
  const changed=[],direct=new Set(edits.map(e=>e.id));
  let downstream=0,clearedErrors=0,newErrors=0;
  for(const i of tabs){
    const a=model.filteredRows[i],b=test.filteredRows[i];
    agentRequire(a.size===b.size&&[...a].every(row=>b.has(row)),
      'The preview changes row visibility. Clear the filters and review again.');
    const left=model.results[i].cells,right=test.results[i].cells;
    function count(key,current,next){
      if(current?.type===next?.type&&current?.text===next?.text&&sameAgentData(current?.array,next?.array))return;
      const x=key%maxCols,y=Math.floor(key/maxCols);
      if(!scope.visible(i,x,y)||!scope.visible(i,x,y,test))return;
      const id=i*tabStride+key;
      if(current?.type!==16&&next?.type===16)newErrors++;
      if(current?.type===16&&next&&next.type!==16)clearedErrors++;
      if(!direct.has(id))downstream++;
      changed.push(id);
    }
    for(const [key,cell] of left)count(key,cell,right.get(key));
    for(const [key,cell] of right)if(!left.has(key))count(key,undefined,cell);
  }
  changed.sort((a,b)=>a-b);
  return {changed,stats:{changed:changed.length,downstream,clearedErrors,newErrors}};
}
function* savedLinkSteps(scope,args={},wholeView=false){
  const plan=yield* savedLinkPlan(scope,args),{counts,sources,tabs}=plan;
  const now=model.lastCalculation,report={...counts,
    items:sources.map(s=>s.meta),rewritten:0,unresolved:counts.linked,comparison:null,effects:null,
    note:'Saved inputs can be incomplete or stale. Missing cells remain blank. Only visible direct cell formulas are eligible. No source files are opened.'};
  if(!counts.sources)return {plan,report,edits:[],changed:[],concerns:[],now};
  yield;
  const copy=cloneWithSnapshots(book);
  const control=yield {copy,now,phase:'Checking the original results'};
  agentRequire(sameAgentResults(model,control),
    'The workbook changed during a control calculation. Recalculate and review again.');
  const edits=yield* stageSavedSources(plan,copy);
  const test=yield {copy,now,phase:'Testing the saved inputs'};
  const observed=wholeView?scope.tabs():tabs;
  const changes=linkPreviewChanges(scope,observed,test,edits);
  const saved=linkPreviewMatches(scope,observed,test);
  const pending=new Set();
  for(const {link,snapshot} of sources)if(!snapshot)for(const r of link.entries)pending.add(r.id);
  report.rewritten=edits.length;report.unresolved=pending.size+counts.excluded;
  report.effects=changes.stats;
  report.comparison=saved?.stats||null;
  return {plan,report,copy,test,now,edits,changed:changes.changed,concerns:saved?.concerns||[]};
}
// The offline reader has no browser APIs. Drive exactly the same checks
// synchronously there, restoring the original bindings between both trials.
function reviewSavedLinks(scope,args={},wholeView=false){
  return finishWorkbookSteps(savedLinkSteps(scope,args,wholeView),
    ({copy,now})=>withAgentWorkbook(copy,model,()=>freshModel(null,now)));
}
function agentPreviewLinks(scope,args){
  // Never return the plan, worksheet names, snapshots, saved answers, raw
  // formulas, paths or scenario values to a tool client.
  return reviewSavedLinks(scope,args).report;
}
