'use strict';
// Show examples built from the granted worksheets. Inserting a command in
// the editor never runs it or sends its arguments to a browser agent.
function agentCommandSample(tool,scope,attached=false){
  const list=scope.tabs(),i=list.includes(book.index)?book.index:list[0];
  const here=i===book.index&&scope.visible(i,a.x,a.y);
  const address=here?agentAddress(i,a.x,a.y):agentAddress(i,0,0);
  const range=here?quoteSheet(book.sheets[i].name)+'!'+selectionAddress():address;
  const tables=list.flatMap(tab=>(book.sheets[tab].tables||[]).filter(t=>{
    const [l,top,r]=t.range;
    return scope.visibleRange(auditId(tab,l,top),auditId(tab,r,top));
  }));
  const currentTable=here?tableAt(a.x,a.y):null;
  const table=tables.includes(currentTable)?currentTable:tables[0];
  const columns=table?.columns||[];
  const source=table?{table:table.name}:{range},field=columns[0]?.name||'Name';
  const ledger=t=>({table:t?.name||'OtherTable',keys:[t?.columns[0]?.name||field]});
  const version=t=>({...ledger(t),fields:[t?.columns[1]?.name||'Amount']});
  const input=address,output=agentAddress(i,here?Math.min(maxCols-1,a.x+1):1,here?a.y:0);
  const watch=[output];
  const keyed={table:table?.name||'Table1',keys:[{field:agentRecordDefaultKey(columns.map(c=>c.name))||'ID',equals:'Example'}]};
  const result=columns.at(-1)?.name||'Amount';
  const examples={
    read_record:{...keyed,fields:[result]},explain_record:{...keyed,field:result},check_record:{...keyed,checks:[{field:result,expected:0}]},
    preview_record:{...keyed,input:columns[1]?.name||'Units',value:5,watch:[result]},
    read_range:{range},check_cells:{checks:[{address,expected:0}]},
    suggest_checks:source,column_profile:source,summarize:{...source,aggregate:'rows',by:field},
    check_table:{...source,rules:[{field,rule:'unique'}]},
    reconcile_tables:{left:ledger(tables[0]),right:ledger(tables[1])},
    compare_records:attached?{before:version(table),after:version(table),attached:true}:
      {before:version(tables[0]),after:version(tables[1])},
    compare_range:{range},explain_change:{address},preview_restore:{address},
    trace:{address},trace_issues:{includeInputs:true},investigate:{address},inspect_spill:{address},explain_formula:{address},find_cells:{text:'Total'},audit_formulas:{range},
    check_rounding:{range,places:2,showAmounts:true},
    check_refresh:tables.some(t=>t.queryName)?{table:tables.find(t=>t.queryName).name}:{sheet:book.sheets[i].name},
    preview_column:{table:table?.name||'Table1',name:'Amount',operation:'product',left:columns[0]?.name||'Units',right:columns[1]?.name||'Price'},
    preview_recovery:{input,values:[1,2,3],checks:[{address:output,expected:120}]},
    preview_inputs:{edits:[{address,value:10}],watch},
    preview_repairs:{range,addresses:[address]},sweep:{input,values:[100,250,500],watch},
    goal_seek:{input,output,goal:120}
  };
  return '/'+tool+(Object.hasOwn(examples,tool)?' '+JSON.stringify(examples[tool]):'');
}
function agentCommandPanel({view,draft,mode,run,note,subtitle,jump,bottom,message,dialog,showReview,signal}){
  const owner=book,baseline=model,revision=storageState.latest;
  const tabs=agentScope().tabs();
  function checkSelection(){
    agentRequire(book===owner&&model===baseline&&storageState.latest===revision&&dialog.open&&!signal.aborted,
      'The workbook changed. Reopen the tool session and select your sheets again.');
  }
  const choices=tabs.map(i=>({i,...checkBox(book.sheets[i].name,i===book.index)}));
  const formulas=checkBox('Allow formula text, explanations and formula proposals');
  const savedLinks=checkBox('Allow previews using saved inputs inside this XLSX');
  const host=element('div','aw-command'),reference={};
  view.append(host);
  function configure(){
    const sheets=element('div','aw-grant-sheets');
    sheets.setAttribute('role','group');sheets.setAttribute('aria-label','Permitted worksheets');
    for(const c of choices)sheets.append(c.row);
    const set=all=>{for(const c of choices)c.el.checked=all||c.i===book.index};
    const current=action('Current sheet',()=>set(false),'outline');
    const every=action('All visible',()=>set(true),'outline');
    const title=group(subtitle('Tool session'),element('div','grow'),current,every);
    const explanation=note('Choose which sheets the tools can read. Visible results can depend on hidden cells or other sheets. Formula text can reveal private constants and references.');
    const access=()=>{
      checkSelection();
      const sheets=choices.filter(c=>c.el.checked).map(c=>book.sheets[c.i].name);
      agentRequire(sheets.length,'Select a visible worksheet.');
      return {sheets,formulas:formulas.el.checked,savedLinks:savedLinks.el.checked};
    };
    const start=run('Start local session',()=>begin(access(),reference.baselineFile),'primary','SquareTerminal');
    const compare=element('details','aw-more aw-command-file');compare.open=!!reference.baselineFile;
    compare.append(element('summary','','Compare with an earlier workbook'),
      note('The same sheet permissions apply to both files. Allow formula access to compare ranges or explain a change. The session keeps a local copy for replay.'),
      agentBaselinePicker(reference,message,()=>{formulas.el.checked=false}));
    host.replaceChildren(title,explanation,sheets,compare,formulas.row,
      ...(workbookSnapshots.has(book)?[savedLinks.row]:[]),
      note('Formula proposals include repairs and new calculated columns. Run up to 16 commands and save observations as a recipe. Changes need a separate review.'));
    const buttons=[];
    if(agentBrowserAvailable()){
      const choose=run('Browser access…',()=>agentBrowserGrant({host,access:access(),baselineFile:reference.baselineFile,begin,configure,subtitle,note,bottom,run}),'outline','SquareArrowOutUpRight');
      buttons.push(choose);
    }
    bottom('Local commands run in Blood. Browser access starts off.',...buttons,start);
  }
  function begin(grant,baselineFile){
    checkSelection();
    const browser=!!grant.tools;
    const active=()=>!signal.aborted&&dialog.open&&host.isConnected;
    const paired=!grant.tools||grant.tools.some(tool=>tool==='compare_records'||agentVersionTools.includes(tool));
    const file=paired?baselineFile:null;
    const session=agentCommandSession(grant,active,file),scope=agentScope(grant);
    const tools=session.tools,history=element('div','aw-command-log');
    let disconnect;
    const stop=action('End session',()=>mode('commands'),'outline','Square');
    const status=element('div','aw-command-status');
    status.setAttribute('role','status');
    const title=group(subtitle(browser?'Browser tools':'Local tools'),element('div','grow'),status);
    const indicator=element('div','aw-hint',grant.sheets.join(' · ')+(grant.formulas?' · Includes formula text':' · No formula text'));
    if(file)indicator.append(element('span','aw-command-baseline',' · Baseline · '+file.name));
    const staged=element('div','aw-command-pending');
    const controls=element('div','aw-command-controls'),bar=element('div','aw-command-bar');
    const picker=selectInput('Command example',tools.map(t=>[t.name,'/'+t.name]),tools[0].name);
    const line=textInput('Tool command','','textarea');
    line.spellcheck=false;line.maxLength=65536;line.rows=2;line.className='aw-command-line';
    const description=element('div','aw-hint'),syntax=element('pre'),help=element('details','aw-more');
    help.append(element('summary','','Input schema'),syntax);
    function describe(tool){
      const item=tools.find(t=>t.name===tool);
      if(!item)return;
      picker.value=tool;
      description.textContent=item.description;
      syntax.textContent=JSON.stringify(item.inputSchema,null,2);
    }
    function example(){
      describe(picker.value);
      line.value=agentCommandSample(picker.value,scope,!!file);
    }
    picker.onchange=()=>{example();line.focus()};
    line.oninput=()=>describe(line.value.trim().match(/^\/([a-z_]+)\b/)?.[1]);
    example();
    async function working(label,fn,request){
      const cancel=new AbortController();
      const pending=AbortSignal.any([signal,cancel.signal,...(request?[request]:[])]);
      controls.inert=record.inert=true;
      execute.disabled=save.disabled=replay.disabled=true;
      const status=element('span','aw-hint',label);
      status.setAttribute('role','status');
      const stop=action('Cancel calculation',()=>cancel.abort(),'outline','X');
      staged.replaceChildren(group(status,element('div','grow'),stop));
      try{
        const answer=await fn(pending);
        agentRequire(!pending.aborted&&active(),'Calculation stopped.');
        return answer;
      }catch(error){
        if(pending.aborted)throw new WorkbookToolError('Calculation stopped.');
        throw toolFailure(error);
      }finally{
        if(active()){
          controls.inert=record.inert=false;
          staged.replaceChildren();
          update();
        }
      }
    }
    const execute=action('Run command',async()=>{
      if(controls.inert)return;
      message.textContent='';
      try{display(await working('Running your command…',s=>session.command(line.value,s)))}
      catch(error){if(active())message.textContent=error.message}
    },'primary','Play');
    line.onkeydown=e=>{
      if(e.key==='Enter'&&(e.metaKey||e.ctrlKey)){e.preventDefault();execute.click()}
    };
    bar.append(picker,description,execute);
    controls.append(bar,line,help);
    const receipt=element('div','aw-command-receipt');
    receipt.setAttribute('role','status');
    const replay=run('Replay',async()=>{
      if(controls.inert)return;
      receipt.textContent='';
      const result=await working('Replaying on a copy…',s=>session.verify(s));
      receipt.textContent=result.identical?'Every field matched on replay · '+result.steps+(result.steps===1?' result':' results'):
        'A result changed on replay at step '+result.step+'. Review it before saving.';
      receipt.classList.toggle('aw-error',!result.identical);
      receipt.scrollIntoView({block:'nearest'});
    },'outline','ListRestart');
    const save=run('Save recipe',()=>{
      const job=session.recipe();
      const pretty=JSON.stringify(job,null,2)+'\n';
      const payload=new TextEncoder().encode(pretty).length<=65536?pretty:JSON.stringify(job);
      download('Khartoum.khrecipe.json',payload,'application/json');
    },'outline','FileDown');
    const record=element('div','aw-command-record');
    record.append(receipt,history);
    host.replaceChildren(title,indicator,staged,controls,record);
    function update(){
      const count=session.entries.length,observed=session.entries.filter(r=>r.observation).length;
      status.textContent=count+' of 16 results';
      replay.disabled=!count;save.disabled=!observed;execute.disabled=count===16;
      bottom(observed?observed+(observed===1?' observation':' observations')+' in recipe · Arguments are saved. Permissions are set again on replay.':
        'Proposals stay out of recipes. Closing this view ends access.',stop,replay,save);
    }
    function display(entry){
      receipt.textContent='';receipt.classList.remove('aw-error');
      const {tool,args,result:data,source,ms}=entry,index=session.entries.length-1;
      const card=element('details','aw-command-card'),section=element('div','aw-report');
      const summary=element('summary'),label=element('strong','',String(index+1).padStart(2,'0')+'  /'+tool);
      summary.append(label,element('span','aw-hint',(source==='local'?'Local':'Shared')+' · '+ms+' ms'));
      const repeat=action('Edit command',()=>{
        describe(tool);line.value='/'+tool+' '+JSON.stringify(args);line.focus();
      },'outline','Pencil');
      const details=element('details','aw-more');
      details.append(element('summary','','Arguments and result'),element('pre','',agentCommandJSON({args,result:data})));
      const preview=()=>run('Preview refresh',()=>{
        draft.refreshFrom='commands';draft.refreshTarget=args;mode('refresh');
      },'outline','RefreshCw');
      if(entry.observation||tool==='preview_links'){
        agentObservation({section,tool,data,index,args,jump,note,preview});
      }else{
        if(tool==='preview_restore')section.append(note(restoreDescription(data)));
        if(tool==='preview_recovery')section.append(recoveryEvidence(data));
        if(tool!=='preview_recovery'||data.proposal)section.append(note(data.changed+' visible cells change · '+data.newErrors+' new errors · '+data.clearedErrors+' errors cleared'));
        if(data.record)section.append(note(agentRecordLabel(args)+' · '+data.record.sheet+' · Row '+data.record.row));
        if(data.proposal?.format===columnPlanType){
          section.append(note(data.table+' · '+data.destination+' · '+auditNumber(data.rows)+' rows'),
            element('code','aw-column-formula',data.formula),columnPreviewTable(data.proposal.request,data.preview));
        }else if(data.proposal){
          section.append(agentResultTable(data.proposal.format===repairPlanType?'Proposed formulas':'Proposed inputs',
            ['Cell','Now','Proposed'],data.proposal.edits.map(edit=>[jump(edit.address),edit.calendar?changeCalendarEntry(edit.calendar,edit.from):String(edit.from===''?'Blank':edit.from),edit.calendar?changeCalendarEntry(edit.calendar,edit.to):String(edit.to)])));
        }
        if(data.outputs.length)section.append(agentResultTable('Watched cells',['Cell','Now','Proposed'],
          data.outputs.map(v=>[jump(v.address),agentCellLabel(v.before),agentCellLabel(v.after)])));
        if(data.proposal)section.append(run('Review changes',()=>showReview(data.proposal,data.checks||null),'outline','FileJson'));
        else if(tool!=='preview_restore'&&tool!=='preview_recovery')section.append(note('These inputs already have the requested values.'));
      }
      section.append(group(details,element('div','grow'),repeat));
      card.append(summary,section);
      for(const item of history.children)item.open=false;
      card.open=true;history.prepend(card);
      update();
      if(session.entries.length===16)disconnect?.();
      if(card.getBoundingClientRect().top>view.getBoundingClientRect().bottom-100)
        summary.scrollIntoView({block:'center'});
    }
    update();
    if(browser)disconnect=agentBrowserTools({session,signal,staged,controls,record,replay,save,status,message,display,update,working});
    else line.focus();
  }
  configure();
}
function agentCommandJSON(value){
  // Keep directional formatting characters visible in the approval view.
  return JSON.stringify(value,null,2).replace(/[\u061c\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]/g,
    c=>'\\u'+c.charCodeAt(0).toString(16).padStart(4,'0'));
}
