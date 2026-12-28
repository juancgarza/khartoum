'use strict';
// A grant belongs to one open workbook. Tool arguments can narrow a search
// but can never add a sheet, disclose formulas or acquire a new command.
function agentScope({sheets,formulas=false,savedLinks=false}={}){
  const index=new Map(),axes=new Map();
  const key=name=>name.toLowerCase();
  const requested=sheets&&new Set(sheets.map(key));
  for(const [i,s] of book.sheets.entries()){
    if(s.hidden||s.chartSheet||requested&&!requested.has(key(s.name)))continue;
    index.set(key(s.name),i);
    axes.set(i,{rows:new Set(hiddenGridRows(s,i)),cols:new Set(hiddenAxis(s,'x'))});
  }
  agentRequire(index.size&&(!requested||requested.size===index.size),'Grant access to an existing visible worksheet.');
  function sheetId(name){
    const i=index.get(key(name));
    agentRequire(i!=null,'Use a visible worksheet within this session.');
    return i;
  }
  function visible(i,x,y,calc=model){
    const s=book.sheets[i],hidden=axes.get(i);
    return !!hidden&&x>=0&&x<maxCols&&y>=0&&y<maxRows&&!hidden.rows.has(y)&&!hidden.cols.has(x)&&!calc.filteredRows[i]?.has(y)&&
      selectableCell(s,x,y)&&!concealedCell(s,x,y);
  }
  function visibleId(id){
    return visible(Math.floor(id/tabStride),id%maxCols,Math.floor(id%tabStride/maxCols));
  }
  // Regions in traces and maps can span whole columns. Check hidden axes
  // with a binary search and never expand an unbounded protected range.
  function visibleRange(first,last){
    if(first===last)return visibleId(first);
    const i=Math.floor(first/tabStride),hidden=axes.get(i);
    if(!hidden||i!==Math.floor(last/tabStride))return false;
    const x=first%maxCols,y=Math.floor(first%tabStride/maxCols);
    const r=last%maxCols,d=Math.floor(last%tabStride/maxCols);
    if(x>r||y>d)return false;
    hidden.rowIndex??=[...hidden.rows].sort((a,b)=>a-b);
    hidden.colIndex??=[...hidden.cols].sort((a,b)=>a-b);
    if(hidden.rowIndex[lowerBound(hidden.rowIndex,y)]<=d||hidden.colIndex[lowerBound(hidden.colIndex,x)]<=r)return false;
    if(!sheetProtected(book.sheets[i]))return true;
    if((r-x+1)*(d-y+1)>4096)return false;
    for(let row=y;row<=d;row++)for(let col=x;col<=r;col++){
      if(!visible(i,col,row))return false;
    }
    return true;
  }
  function area(address){
    const pos=address.lastIndexOf('!');
    agentRequire(pos>0,'Include the sheet name and an A1 reference, such as Plan!G5.');
    let title=address.slice(0,pos);
    if(title.startsWith("'")&&title.endsWith("'"))title=title.slice(1,-1).replaceAll("''","'");
    const i=sheetId(title),parts=address.slice(pos+1).split(':');
    agentRequire(parts.length<=2&&parts.every(isA1Address),'Use one A1 cell or rectangular range.');
    const [[l,t],[r,d]=[l,t]]=parts.map(s=>position(s.replaceAll('$','').toUpperCase()));
    agentRequire(l<=r&&t<=d,'Start the range at its upper left cell.');
    return {i,range:[l,t,r,d]};
  }
  function at(i,x,y){
    agentRequire(visible(i,x,y),'Choose a visible, accessible cell in the granted worksheets.');
    return {i,x,y,id:auditId(i,x,y),address:agentAddress(i,x,y)};
  }
  function point(address){
    const {i,range:[x,y,r,d]}=area(address);
    agentRequire(x===r&&y===d,'Choose a single cell.');
    return at(i,x,y);
  }
  const tabs=sheet=>sheet==null?[...index.values()]:[sheetId(sheet)];
  return {visible,visibleId,visibleRange,at,point,area,tabs,sheetId,formulas:formulas===true,savedLinks:savedLinks===true};
}
function agentAddress(i,x,y){
  return quoteSheet(book.sheets[i].name)+'!'+ref(x,y);
}
function agentText(value,limit=160){
  const s=String(value);
  if(s.length<=limit)return s;
  const clipped=s.slice(0,limit-1);
  return clipped.replace(/[\ud800-\udbff]$/,'')+'…';
}
function agentPage(items,{limit=12,offset=0}){
  const page=items.slice(offset,offset+limit);
  return {items:page,total:items.length,next:offset+page.length<items.length?offset+page.length:null};
}
const agentVersionReads=['compare_range','explain_change'];
const agentVersionTools=[...agentVersionReads,'preview_restore'];
const agentExplanations=['explain_formula','explain_record'];
function agentToolAccess(grant,reference=null){
  const allowed=new Set(grant.tools||Object.keys(agentContracts));
  if(grant.savedLinks!==true){
    agentRequire(!grant.tools?.includes('preview_links'),'Allow saved workbook inputs before requesting preview_links.');
    allowed.delete('preview_links');
  }
  if(grant.formulas!==true)for(const tool of ['preview_repairs','preview_recovery','trace_issues','inspect_spill','investigate',...agentExplanations,...agentVersionTools,'preview_column']){
    agentRequire(!grant.tools?.includes(tool),'Grant formula access before requesting '+tool+'.');
    allowed.delete(tool);
  }
  if(allowed.has('preview_recovery'))agentRequire(recoveryTools.every(t=>allowed.has(t)),
    'Grant trace_issues, check_cells and preview_inputs to use preview_recovery.');
  if(allowed.has('investigate'))agentRequire(allowed.has('trace_issues'),'Grant trace_issues to use investigate.');
  if(!reference)for(const tool of agentVersionTools){
    agentRequire(!grant.tools?.includes(tool),'Attach an earlier workbook before requesting '+tool+'.');
    allowed.delete(tool);
  }
  agentRequire(allowed.size&&[...allowed].every(key=>Object.hasOwn(agentContracts,key)),
    'Choose one or more known workbook tools.');
  return allowed;
}
function validateToolInput(allowed,name,args){
  agentRequire(allowed.has(name),'Tool unavailable for this workbook session.');
  agentRequire(agentCheck(agentContracts[name].inputSchema,args),'Invalid arguments for '+name+'. Check its input schema.');
}
function toolReply(result){
  // Return plain copies only. Never give tool clients a writable reference
  // to a worksheet, a model object or a cached proposal.
  const data=JSON.stringify({untrustedData:true,...result});
  agentRequire(new TextEncoder().encode(data).length<=65536,'Too much output. Request a smaller range or fewer items.');
  return JSON.parse(data);
}
function toolFailure(error){
  if(error instanceof WorkbookToolError)return error;
  // Parser and calculation exceptions can contain private workbook text.
  return new WorkbookToolError('Unable to complete this calculation. Check the source in Khartoum.');
}
function agentSession(grant={},reference=null,immutable=false){
  // Only a reader over immutable input bytes can reuse an issue graph
  // between calls. Replays have fresh sessions. Proposal checks use a
  // separate scope and always calculate their own results.
  const traceMemo=immutable?{}:null;
  const owner=book,baseline=model,scope=agentScope(grant);
  const versionGrant={sheets:grant.sheets?[...grant.sheets]:undefined,formulas:scope.formulas};
  const handlers={
    preview_restore:(reader,args)=>finishWorkbookSteps(restoreSteps(versionGrant,args,reference),agentCalculateStep),
    compare_range:(reader,args)=>agentCompareRange(reader,args,reference,versionGrant),
    explain_change:(reader,args)=>agentExplainChange(versionGrant,args,reference),
    compare_records:(reader,args)=>agentCompareRecords(reader,args,reference,versionGrant),
    check_links:agentCheckLinks,preview_links:agentPreviewLinks,
    overview:agentOverview,worksheet_links:agentWorksheetLinks,read_range:agentRange,read_record:agentReadRecord,check_record:agentCheckRecord,preview_record:agentPreviewRecord,
    find_cells:agentFind,check_cells:agentCheckCells,check_table:agentCheckTable,check_rounding:agentCheckRounding,check_refresh:agentCheckRefresh,reconcile_tables:agentReconcile,suggest_checks:agentSuggestTable,
    error_cells:agentErrors,inspect_spill:agentSpill,
    preview_recovery:(reader,args)=>agentRecovery(reader,args,allowed),
    investigate:(reader,args)=>agentInvestigate(reader,args,allowed),
    trace_issues:(reader,args)=>agentIssueTrace(reader,args,reader===scope&&!args.requireClean?traceMemo:null),
    audit_formulas:agentAuditFormulas,column_profile:agentProfile,summarize:agentSummarize,trace:agentTrace,check_excel:agentCheckExcel,
    preview_inputs:agentPreview,sweep:agentSweep,goal_seek:agentGoalSeek,
    preview_repairs:agentPreviewRepairs,explain_formula:agentExplain,explain_record:agentExplainRecord,preview_column:agentPreviewColumn
  };
  const allowed=agentToolAccess(grant,reference);
  function tools(){return [...allowed].map(name=>({name,...structuredClone(agentContracts[name])}))}
  // Only checkPlan can dispatch against a temporary workbook. External
  // calls stay bound to the exact owner and model used at startup.
  function invoke(name,args={},reader){
    validateToolInput(allowed,name,args);
    try{return toolReply(handlers[name](reader,args))}
    catch(error){throw toolFailure(error)}
  }
  function call(name,args){
    agentRequire(book===owner&&model===baseline,'The workbook changed. Start a new session.');
    return invoke(name,args,scope);
  }
  const recipes=agentRecipeAccess(allowed,call);
  function checkPlan(plan,job){
    agentRequire(book===owner&&model===baseline,'The workbook changed. Start a new session.');
    const tool=plan?.format===recordPlanType?'preview_record':plan?.format===columnPlanType?'preview_column':plan?.format===repairPlanType?'preview_repairs':'preview_inputs';
    agentRequire(allowed.has(tool),'Grant '+tool+' before checking this proposal.');
    const steps=recipes.assertions(job);
    return agentPlanChecks(scope,plan,steps,recipes.receipt,invoke);
  }
  function planQuestion(target,text){
    agentRequire(book===owner&&model===baseline,'The workbook changed. Start a new session.');
    return agentQuestionPlan(scope,allowed,target,text);
  }
  return Object.freeze({tools,call,recipes,checkPlan,planQuestion});
}
// A recipe is an ordered list of unprivileged observations. Validate the
// entire shape and tool list before running a single step. Every execution
// still passes through the session guard, including after a sheet change.
function agentRecipeAccess(allowed,call){
  const format='khartoum.recipe/v1';
  const observations=Object.freeze(['overview','read_range','read_record','check_record','check_cells','check_table','check_rounding','check_refresh','reconcile_tables','compare_records','suggest_checks','find_cells','error_cells',
    'audit_formulas','column_profile','summarize','check_excel','check_links','worksheet_links','trace','trace_issues','inspect_spill','investigate',...agentExplanations,...agentVersionReads,'sweep'].filter(name=>allowed.has(name)));
  function validate(job){
    const object=(o,keys)=>o&&typeof o==='object'&&!Array.isArray(o)&&
      [Object.prototype,null].includes(Object.getPrototypeOf(o))&&Object.keys(o).every(k=>keys.includes(k));
    agentRequire(object(job,['format','steps'])&&job.format===format&&Array.isArray(job.steps)&&
      job.steps.length>0&&job.steps.length<=16,'Use a khartoum.recipe/v1 file with 1 to 16 steps.');
    for(const [i,step] of job.steps.entries()){
      agentRequire(object(step,['tool','args'])&&observations.includes(step.tool),
        'Step '+(i+1)+' is unavailable. Only permitted observations can be replayed.');
      agentRequire(agentCheck(agentContracts[step.tool].inputSchema,step.args===undefined?{}:step.args),
        'Check the arguments in step '+(i+1)+' ('+step.tool+').');
      if(step.tool==='suggest_checks')agentRequire(!!step.args?.range!==!!step.args?.table,'Use a single table or a range for suggestions.');
      if(step.tool==='check_table')agentValidateTable(step.args);
      if(step.tool==='check_rounding')validateRoundingCheck(step.args||{});
      if(step.tool==='check_refresh')validateRefreshCheck(step.args||{});
      if(step.tool==='reconcile_tables')validateReconciliation(step.args);
      if(step.tool==='compare_records')validateRevision(step.args);
      if(step.tool==='trace_issues')issueArguments(step.args||{});
      if(step.tool==='check_excel')agentDateArguments(step.args||{});
      if(['read_record','check_record','explain_record'].includes(step.tool))agentValidateRecord(step.args);
      if(step.tool==='check_cells'||step.tool==='check_record')for(const item of step.args.checks)agentCheckRule(item);
    }
    agentRequire(new TextEncoder().encode(JSON.stringify(job)).length<=65536,'Use a recipe up to 64 KiB.');
    return structuredClone(job.steps);
  }
  // Capture is a local user action. It cannot be requested by an MCP
  // client, a recipe, a chat response or any workbook data.
  function capture(range,read=call){
    agentRequire(allowed.has('check_cells'),'Cell checks are unavailable in this session.');
    agentRequire(!model.pendingCalculation?.size,'Recalculate before saving expected values.');
    const {cells}=read('read_range',{range});
    agentRequire(cells.length<=24,'Choose a range of 1 to 24 cells to check.');
    const checks=cells.map(({address,type,value,clipped})=>{
      agentRequire(!clipped,'Choose cells with at most 160 characters per value.');
      return {address,expected:value,...(type==='error'?{rule:'error'}:{})};
    });
    const step={tool:'check_cells',args:{checks}};
    validate({format,steps:[step]});
    return step;
  }
  function assertions(job){
    const steps=validate(job);
    for(const [i,{tool,args}] of steps.entries()){
      agentRequire(agentCheckStep(tool,args),'Step '+(i+1)+' is an observation. Use a recipe containing only checks.');
    }
    return steps;
  }
  function receipt(steps){
    let checked=0,failed=0;
    for(const {tool,result} of steps)if(agentCheckStep(tool,result)){
      checked+=result.checked;failed+=result.failed;
    }
    return {steps,...(checked?{checks:{checked,passed:checked-failed,failed,ok:failed===0}}:{})};
  }
  return Object.freeze({format,observations,validate,capture,assertions,receipt});
}
