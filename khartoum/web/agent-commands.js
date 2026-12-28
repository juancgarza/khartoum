'use strict';
// Commands map to the same checked JSON objects as the CLI. No source code,
// file paths, workbook writes or alternate tool registries are accepted.
function agentCommand(line){
  const parts=line.trim().match(/^\/([a-z][a-z_]*)(?:\s+([\s\S]+))?$/);
  agentRequire(parts,'Use /tool followed by its arguments. Try /overview.');
  const [,tool,raw]=parts;
  agentRequire(Object.hasOwn(agentContracts,tool),'Choose a tool from this session.');
  if(!raw)return {tool,args:{}};
  const shorthand=new Map([
    ['overview','sheet'],['read_range','range'],['find_cells','text'],['error_cells','sheet'],
    ['trace','address'],['trace_issues','address'],['investigate','address'],['inspect_spill','address'],['explain_formula','address'],['audit_formulas','range'],['worksheet_links','sheet'],['check_links','sheet'],['preview_links','sheet'],['check_excel','sheet'],
    ['check_refresh','table'],['check_rounding','range'],['compare_range','range'],['explain_change','address'],['preview_restore','address']
  ]);
  if(shorthand.has(tool)&&!raw.startsWith('{'))return {tool,args:{[shorthand.get(tool)]:raw}};
  if(['suggest_checks','column_profile'].includes(tool)&&!raw.startsWith('{'))
    return {tool,args:raw.includes('!')?{range:raw}:{table:raw}};
  let args;
  try{args=JSON.parse(raw)}catch{throw new WorkbookToolError('Check the JSON arguments for /'+tool+'.')}
  return {tool,args};
}

function agentCommandSession(grant,active,baselineFile=null){
  const access=structuredClone(grant);
  const ticket=agentRevision(),{owner,baseline,revision,now}=ticket;
  const allowed=agentToolAccess(access,baselineFile),entries=[];
  const recipes=agentRecipeAccess(allowed),observations=recipes.observations;
  const tools=[...allowed].map(name=>({name,...structuredClone(agentContracts[name])}));
  let snapshot;
  const valid=()=>active()&&book===owner&&model===baseline&&revision===storageState.latest&&model.lastCalculation===now;
  function ready(signal){
    agentRequire(valid(),'The workbook or session changed. Start a new tool session.');
    agentRequire(!signal?.aborted,'Calculation stopped.');
  }
  async function read(tool,args,signal,replay=null){
    ready(signal);
    validateToolInput(allowed,tool,args);
    const grant={...access,tools:[tool]},guard=()=>ready(signal);
    if(tool==='preview_recovery')
      return workerToolRead(tool,args,{...access,tools:recoveryTools.filter(t=>allowed.has(t))},ticket,signal,guard,null,replay);
    if(tool==='investigate')
      return workerToolRead(tool,args,{...access,...investigationGrant(allowed)},ticket,signal,guard,null,replay);
    if(['check_links','preview_links','check_excel','trace_issues'].includes(tool))
      return workerToolRead(tool,args,grant,ticket,signal,guard,null,replay);
    let reference;
    if(agentNeedsBaseline([{tool,args}])){
      // Only the selected file can supply data. Keep its bytes private
      // and calculate a fresh copy on replay and again on approval.
      agentRequire(baselineFile,'Choose a baseline workbook when starting a session.');
      snapshot??=await agentBaselineBytes(baselineFile);
      ready(signal);
      reference=await agentBaselineData(snapshot,{ticket,signal,guard});
      ready(signal);
      if(tool==='explain_change'||tool==='preview_restore')
        return changeWorkerRead(args,reference,{ticket,signal,guard},null,grant,replay,tool);
    }
    const call=()=>agentSession(grant,reference).call(tool,args);
    return replay?withAgentWorkbook(replay.copy,replay.test,call):call();
  }
  async function calculate(tool,args,source,signal){
    ready(signal);
    agentRequire(entries.length<16,'This session has 16 results. Save the observations or start another session.');
    const input=structuredClone(args);
    const started=performance.now();
    const result=await read(tool,input,signal);
    ready(signal);
    const ms=Math.ceil(performance.now()-started);
    return {tool,args:input,result,source,ms,observation:observations.includes(tool)};
  }
  async function authorize(entry,signal){
    // Recreate visibility and grant on approval. An interrupted second read
    // cannot publish an earlier result or add it to the accepted history.
    const next=await read(entry.tool,entry.args,signal);
    ready(signal);
    agentRequire(sameAgentData(entry.result,next),'The answer changed. No result was shared.');
  }
  function remember(entry){
    ready();
    agentRequire(entries.length<16,'The session is full.');
    entries.push(entry);
    return entry;
  }
  async function command(line,signal){
    agentRequire(new TextEncoder().encode(line).length<=65536,'Use a command up to 64 KiB.');
    const {tool,args}=agentCommand(line);
    const entry=await calculate(tool,args,'local',signal);
    ready(signal);
    return remember(entry);
  }
  function recipe(){
    const format=recipes.format;
    const steps=entries.filter(e=>e.observation).map(({tool,args})=>({tool,args}));
    return {format,steps:recipes.validate({format,steps})};
  }
  async function verify(signal){
    ready(signal);
    agentCheckCalc();
    agentRequire(entries.length,'Run a command before replaying it.');
    // A new calculation uses the same time, inputs and imported reference
    // values. Never grant the rest of the workbook during a comparison.
    const copy=cloneWithSnapshots(owner);
    const test=await agentWorkerModel(ticket,copy,signal,()=>ready(signal),null,'Command replay');
    const first={steps:entries.map(({tool,result})=>({tool,result}))},second={steps:[]};
    for(const {tool,args} of entries){
      const result=await read(tool,args,signal,{copy,test});
      second.steps.push({tool,result});
    }
    ready(signal);
    return agentBatch.verify(first,second);
  }
  return Object.freeze({tools,entries,command,calculate,authorize,remember,recipe,verify,valid});
}
