'use strict';
// Workbench recipes share the CLI's grammar and guarded dispatch. Review
// the steps first. Opening a file never starts a calculation or a download.
function agentRankingLine(ranges,input){
  if(!ranges.length)return null;
  const item=ranges[0],low=item.minimum,high=item.maximum;
  const date=item.measure!=='number';
  const target=(name,edge)=>name+' '+item.address+' · '+agentDisplay(edge.result)+' at '+input+' = '+edge.inputs.join(', ');
  const line=element('p','aw-ranking');
  if(low.result.value===high.result.value)line.textContent='Same '+item.address+' for all numeric results · '+agentDisplay(low.result);
  else line.textContent=target(date?'Earliest':'Lowest',low)+'   /   '+target(date?'Latest':'Highest',high);
  if(item.skipped)line.append(' · '+item.skipped+' excluded');
  return line;
}
const agentStepNames={overview:'Workbook overview',read_range:'Read cells',read_record:'Read record',explain_record:'Explain record formula',check_record:'Check record',check_cells:'Check cell values',error_cells:'Find errors',audit_formulas:'Check formula patterns',
  check_table:'Check table',check_rounding:'Check rounding',check_refresh:'Check a linked result',check_links:'Check external links',preview_links:'Preview saved sources',reconcile_tables:'Reconcile tables',compare_records:'Compare records',compare_range:'Compare a range',explain_change:'Explain a change',suggest_checks:'Suggested table rules',worksheet_links:'Worksheet relationships',find_cells:'Find text',column_profile:'Column profile',summarize:'Analyze data',check_excel:'Check Excel results',trace:'Trace formulas',trace_issues:'Trace issues',investigate:'Investigate workbook',inspect_spill:'Inspect spill',explain_formula:'Explain formula',sweep:'Compare inputs'};
function agentStepText({tool,args={}}){
  // Include all parameters, even ones the small editor cannot create.
  if(tool==='investigate')return [args.sheet||'All visible sheets',...(args.address?[args.address]:[]),
    'Up to '+(args.budget??8)+' steps',...(args.testDates?['Include date trials']:[])].join(' · ');
  if(!Object.keys(args).length)return 'All visible sheets';
  if(tool==='check_table')return [args.table||args.range,...args.rules.map(agentRuleText),
    args.visibleOnly?'Visible rows only':'All rows',...(args.offset!=null?['Offset '+args.offset]:[]),
    ...(args.limit!=null?['Limit '+args.limit]:[])].join('  ·  ');
  if(tool==='compare_range')return [args.range,'Baseline file',rangeReviewRules[args.rule||'unchanged'],...(args.requireSaved?['Require saved matches']:[]),
    ...(args.tolerance?['Tolerance '+args.tolerance]:[]),args.includeValues?'Include numbers and logical values':'Addresses and counts only',
    'Show '+(args.show||'all'),...(args.offset!=null?['Offset '+args.offset]:[]),...(args.limit!=null?['Limit '+args.limit]:[])].join(' · ');
  if(tool==='explain_change')return args.address+' · Baseline file · '+(args.requireSaved?'Require saved matches · ':'')+(args.includeFormula?'Test one revised formula · ':'')+(args.includeReplacement?'Test one formula replacement · ':'')+(args.includeCalendar?'Allow calendar results · ':'')+(args.includeValues?'Input values, contributions and trials':'Addresses and counts only');
  if(tool==='compare_records'){
    const {before,after,attached,formulas,tolerance,...page}=args;
    const describe=s=>(s.table||s.range)+' keyed by '+s.keys.join(' + ')+' · '+s.fields.join(', ');
    return [(attached?'Baseline file · ':'')+describe(before)+' → '+describe(after),
      formulas?'Values and relative formulas':'Values only','Tolerance '+(tolerance??0),
      ...Object.entries(page).map(([k,v])=>k+' '+v)].join('  ·  ');
  }
  if(tool==='reconcile_tables'){
    const {left,right,text,duplicates,tolerance,decimals,visibleOnly,...page}=args;
    const describe=side=>(side.table||side.range)+' ('+side.keys.join(' + ')+')';
    const fields=[describe(left)+' ↔ '+describe(right),reconciliationTextModes[text||'exact'],
      reconciliationModes[duplicates||'review'],visibleOnly?'Visible rows only':'All rows'];
    if(left.amount)fields.push(left.amount+' ↔ '+right.amount,
      decimals==null?'Full precision':'Round each row to '+decimals+' places','Tolerance '+(tolerance??0));
    return [...fields,...Object.entries(page).map(([key,value])=>key+' '+value)].join('  ·  ');
  }
  if(tool==='explain_record')return [agentRecordLabel(args),args.field,
    ...['limit','offset'].filter(k=>args[k]!=null).map(k=>k+' '+args[k])].join('  ·  ');
  if(tool==='read_record'||tool==='check_record')return [agentRecordLabel(args),...(args.fields||
    args.checks.map(c=>c.field+' '+agentRuleCondition(c)))].join('  ·  ');
  if(tool==='check_cells')return args.checks.map(row=>row.address+' '+agentRuleCondition(row)).join('  ·  ');
  return Object.entries(args).map(([key,value])=>key+' '+JSON.stringify(value)).join('   ·   ');
}
function agentRuleCondition({rule='equals',expected,tolerance}){
  const label=({equals:'=',minimum:'≥',maximum:'≤',error:'error'})[rule];
  return label+' '+(expected===null?'blank':JSON.stringify(expected))+(tolerance==null?'':' ± '+tolerance);
}
// Draft validation checks the grammar without granting access to any cell.
// A file can request an explanation. Only a separate click can enable one.
function agentDraftSteps(session,job,checksOnly=false){
  const gated=['trace_issues','investigate','inspect_spill',...agentExplanations,...agentVersionReads];
  const permissions=Array.isArray(job?.steps)&&job.steps.some(s=>gated.includes(s?.tool))?
    agentRecipeAccess(new Set([...session.recipes.observations,...gated])):session.recipes;
  return checksOnly?permissions.assertions(job):permissions.validate(job);
}
function agentRecipePanel({session,selected,view,draft,run,mode,note,subtitle,jump,bottom,active,message,ticket,signal}){
  const names=agentStepNames;
  const format=session.recipes.format;
  const recipe=()=>({format,steps:draft.steps});
  const check=()=>agentDraftSteps(session,recipe());
  const downloadJson=(name,data)=>{
    const raw=JSON.stringify(data,null,2)+'\n';
    if(data.format)agentRequire(new TextEncoder().encode(raw).length<=65536,'Shorten this recipe before saving.');
    download('Khartoum.'+name+'.json',raw,'application/json');
  };
  const save=run('Save recipe',()=>{check();downloadJson('khrecipe',recipe())},'outline','FileDown');
  const refresh=steps=>{
    draft.steps=steps;draft.result=null;mode('recipes');
  };
  const files=run('Check files…',()=>{check();mode('files')},'outline','FileUp');
  if(!draft.steps)draft.steps=[{tool:'overview'},{tool:'error_cells'}];
  if(draft.result){
    const bar=group(subtitle('Recipe results'),element('span','aw-tag',draft.steps.length+' of '+draft.steps.length+' complete'));
    view.append(bar);
    const counts=draft.result.checks;
    if(counts){
      const label=draft.result.steps.some(s=>s.tool==='audit_formulas'||s.tool==='check_table'||s.tool==='check_rounding'||s.tool==='check_refresh'||s.tool==='reconcile_tables'||s.tool==='compare_records'||s.tool==='compare_range'||s.tool==='trace_issues'||s.tool==='check_excel')?' checks passed':' cell checks passed';
      const verdict=element('p','aw-verdict'+(counts.ok?'':' aw-failed'),counts.passed+' of '+counts.checked+
        label+(counts.ok?'':' · '+counts.failed+' to review'));
      verdict.setAttribute('role','status');view.append(verdict);
    }
    for(const [i,{tool,result}] of draft.result.steps.entries()){
      const section=element('section','aw-report');
      section.append(subtitle((i+1)+'   '+names[tool]));
      agentObservation({section,tool,data:result,index:i,args:draft.steps[i].args,note,jump,
        preview:()=>run('Preview refresh',()=>{
          draft.refreshFrom='recipes';draft.refreshTarget=result.table?{table:result.table}:{sheet:result.sheet};mode('refresh');
        },'outline','RefreshCw')});
      view.append(section);
    }
    const back=action('Edit recipe',()=>refresh(draft.steps),'outline','ArrowLeft');
    const saveResults=run('Save results',()=>downloadJson('results',draft.result),'primary','FileDown');
    bottom(draft.steps.some(s=>s.tool.endsWith('_record'))?'Saved recipes include keys and any expected values. Review them before sharing.':
      draft.steps.some(s=>s.tool==='check_cells')?'A recipe with cell checks includes expected values. Review the file before sharing.':
      'Results contain workbook data. A recipe includes the step inputs.',back,save,saveResults);
    back.focus();return;
  }
  const list=element('ol','aw-checks');
  list.setAttribute('aria-label','Recipe steps');
  for(const [i,step] of draft.steps.entries()){
    const item=element('li'),label=element('div','aw-step-label');
    label.append(element('strong','',names[step.tool]),element('code','',agentStepText(step)));
    const remove=action('Remove',()=>refresh(draft.steps.filter((_,n)=>n!==i)),'outline');
    remove.setAttribute('aria-label','Remove step '+(i+1)+' · '+names[step.tool]);
    item.append(element('span','aw-index',String(i+1)),label,remove);list.append(item);
  }
  if(!draft.steps.length)list.append(element('li','aw-empty','Add your first check or open a recipe.'));
  const picker=element('input');picker.type='file';picker.accept='.json,application/json';picker.hidden=true;
  const open=run('Open recipe…',()=>picker.click(),'outline','FileUp');
  async function load(file){
    if(!file)return;
    try{
      agentRequire(file.size<=65536,'Choose a JSON recipe up to 64 KiB.');
      const text=await file.text();
      if(!active()||!picker.isConnected)return;
      let input;
      try{input=JSON.parse(text)}catch{throw new WorkbookToolError('Open a valid JSON recipe.')}
      const steps=agentDraftSteps(session,input);
      delete draft.baselineFile;refresh(steps);
    }catch(e){if(active())message.textContent=e.message}
    finally{picker.value=''}
  }
  picker.onchange=()=>load(picker.files[0]);
  list.ondragover=e=>e.preventDefault();
  list.ondrop=e=>{e.preventDefault();e.stopPropagation();load(e.dataTransfer.files[0])};
  const tables=action('Table rules…',()=>mode('tables'),'outline','ListChecks');
  const pairs=action('Reconcile…',()=>mode('reconcile'),'outline','ArrowRightLeft');
  const header=group(subtitle('Repeat workbook checks'),element('div','grow'),pairs,tables,open,picker);
  const label=note('Open a recipe or build one below. Review each step, then run it against the current workbook.');
  const options=['read_range','check_cells','audit_formulas','column_profile','summarize','trace','trace_issues','inspect_spill','explain_formula','compare_range','explain_change','worksheet_links','check_links','find_cells','error_cells','overview'];
  const linked=agentLinkedResults();
  const destination=selectInput('Linked result',linked.map(({title},i)=>[i,title]),Math.max(0,linked.findIndex(r=>r.active)));
  if(linked.length)options.push('check_refresh');
  if(importBaselines.has(importChecks.get(book)))options.push('check_excel');
  const type=selectInput('Check to add',options.map(key=>[key,names[key]]));
  const data=element('div','aw-step-data');
  const input=textInput('Range or cell',''),heading=element('small','aw-hint');
  const question=textInput('Question for this step','');
  question.maxLength=1000;question.placeholder='Question using column names';
  const range=quoteSheet(current().name)+'!'+selectionAddress();
  const revised=checkBox('Test one revised formula on copies');
  const replacement=checkBox('Test one formula replaced by an input, or the reverse');
  const calendar=checkBox('Allow date and time results in Excel serial days');
  const condition=selectInput('Range check',Object.entries(rangeReviewRules));
  const values=checkBox('Include numbers and logical values');
  const strictRange=checkBox('Require exact saved results for every formula');
  const amounts=checkBox('Show input values and contributions');
  const strict=checkBox('Require exact saved results in both files');
  const issueBasis=selectInput('Issues to trace',[['errors','Current errors'],['saved','Differences from saved Excel results']]);
  const clean=checkBox('Require zero visible issues'),space=checkBox('Look for nearby empty space');
  const dates=checkBox('Compare date settings'),matches=checkBox('Require current Excel results to match');
  function edit(){
    const kind=type.value,table=tableAt(),fromData=kind==='column_profile'||kind==='summarize';
    data.replaceChildren();message.textContent='';
    if(kind==='check_refresh'){
      data.append(destination,element('small','aw-hint','Compare visible workbook inputs with saved results. No cells change.'));
      return;
    }
    if(kind==='trace_issues'){
      data.append(issueBasis,clean.row,element('small','aw-hint','All visible sheets. Formula access is required when you run this step.'));
      return;
    }
    if(kind==='overview'||kind==='error_cells'||kind==='check_excel'||kind==='check_links'||kind==='worksheet_links'){
      data.append(element('span','aw-hint','All visible sheets'));
      if(kind==='check_excel')data.append(dates.row,matches.row);
      return;
    }
    const label=kind==='audit_formulas'?'Formula range':kind==='check_cells'?'Range to check':kind==='find_cells'?'Text to find':kind==='trace'||kind==='inspect_spill'||kind==='explain_formula'||kind==='explain_change'?'Formula cell':
      fromData?'Table name or range':'Range or cell';
    input.placeholder=label;input.setAttribute('aria-label',label);
    input.value=kind==='trace'||kind==='inspect_spill'||kind==='explain_formula'||kind==='explain_change'?selected:kind==='find_cells'?'':fromData&&table?table.name:range;
    input.spellcheck=false;
    data.append(input);
    if(kind==='inspect_spill')data.append(space.row);
    if(kind==='compare_range')data.append(condition,values.row,strictRange.row);
    if(kind==='explain_change')data.append(amounts.row,revised.row,replacement.row,calendar.row,strict.row);
    if(kind==='audit_formulas'){
      if(table&&a.x===b.x&&a.y===b.y)input.value=quoteSheet(current().name)+'!'+selectionAddress(tableBody(table));
      data.append(element('small','aw-hint','Check repeated formulas across rows and down columns.'));
    }
    if(kind==='summarize')data.append(question);
    if(kind==='check_cells')data.append(element('small','aw-hint','Add step copies the current results of 1–24 cells as expected values.'));
  }
  type.onchange=edit;edit();
  const add=run('Add step',()=>{
    const tool=type.value,raw=input.value.trim(),addr=raw.includes('!')?raw:quoteSheet(current().name)+'!'+raw;
    if(tool==='check_cells'){
      const step=session.recipes.capture(addr);
      const steps=[...draft.steps,step];
      agentDraftSteps(session,{format,steps});
      refresh(steps);return;
    }
    const args={};
    if(tool==='check_refresh')Object.assign(args,linked[destination.selectedIndex].args);
    if(tool==='find_cells')args.text=raw;
    if(tool==='trace_issues'){
      args.basis=issueBasis.value;
      if(clean.el.checked)args.requireClean=true;
    }
    if(tool==='inspect_spill'&&space.el.checked)args.suggestSpace=true;
    if(tool==='check_excel'&&dates.el.checked)args.suggestDates=true;
    if(tool==='check_excel'&&matches.el.checked)args.requireMatch=true;
    if(tool==='trace'||tool==='inspect_spill'||tool==='explain_formula'||tool==='explain_change')args.address=addr;
    if(tool==='explain_change'){
      args.includeValues=amounts.el.checked;
      if(revised.el.checked)args.includeFormula=true;
      if(calendar.el.checked)args.includeCalendar=true;
      if(replacement.el.checked)args.includeReplacement=true;
      if(strict.el.checked)args.requireSaved=true;
    }
    if(tool==='compare_range'){
      Object.assign(args,{range:addr,rule:condition.value,show:'failed',includeValues:values.el.checked});
      if(strictRange.el.checked)args.requireSaved=true;
    }
    if(tool==='read_range'||tool==='audit_formulas')args.range=addr;
    if(tool==='column_profile'||tool==='summarize'){
      if(tool==='summarize'){
        args.question=question.value.trim();
        agentRequire(!!args.question,'Enter a question using the column headings.');
      }
      if(raw.includes('!')||raw.includes(':')||isA1Address(raw))args.range=addr;
      else args.table=raw;
    }
    const steps=[...draft.steps,{tool,args}];
    agentDraftSteps(session,{format,steps});
    refresh(steps);
  },'outline','Plus');
  const form=element('div','aw-add-step');form.append(type,data,add);
  const savedValues=draft.steps.some(step=>step.tool==='check_cells');
  heading.textContent=draft.steps.some(s=>s.tool.endsWith('_record'))?'These steps include record keys and any expected values. Review them before sharing.':savedValues?'This recipe includes expected values from cells. Review them before sharing.':
    'Use Compare inputs to add a scenario. Saved steps include questions, search text, input choices and cell references.';
  view.append(header,label,list,form,heading);
  const explains=draft.steps.some(step=>agentExplanations.includes(step.tool));
  const attached=agentNeedsBaseline(draft.steps),patterns=agentComparesFormulas(draft.steps);
  if(attached)view.append(agentBaselinePicker(draft,message,()=>{permission.el.checked=false}));
  const permission=checkBox(draft.steps.some(s=>s.tool==='trace_issues'||s.tool==='investigate'||s.tool==='inspect_spill')?'Allow formula access for issue tracing and other formula steps in this run':
    patterns?'Allow formula comparisons and any explanation steps in this run':
    'Allow formula text and intermediate values for explanation steps in this run');
  if(draft.steps.some(s=>s.tool==='investigate'))view.append(note(investigationPermission));
  if(explains||patterns)view.append(permission.row);
  const execute=run('Run recipe',async()=>{
    const steps=check(),result={steps:[]};
    agentRequire(!explains||permission.el.checked,'Allow formula access before running explanation steps.');
    agentRequire(!patterns||permission.el.checked,'Allow formula access before comparing formulas.');
    const file=draft.baselineFile;
    agentRequire(!attached||file,'Choose a baseline workbook for this comparison.');
    const task={ticket,signal,guard:()=>agentRequire(active()&&draft.baselineFile===file,'Recipe stopped.')};
    const status=note(attached?'Reading the baseline…':'Starting checks…');status.setAttribute('role','status');
    const stop=action('Stop',()=>refresh(draft.steps),'outline');
    view.replaceChildren(subtitle('Running recipe'),status);
    bottom('The workbook stays open and unchanged.',stop);stop.focus();
    let baseline;
    if(attached)try{baseline=await agentBaselineRead(file,task)}
    catch(error){
      if(active()){refresh(draft.steps);message.textContent=error.message}
      return;
    }
    if(!active()||draft.baselineFile!==file)return;
    const comparisons=['compare_records','compare_range'].filter(name=>steps.some(s=>s.tool===name));
    const comparison=comparisons.length?agentSession({formulas:patterns,tools:comparisons},baseline):null;
    const reader=explains||steps.some(s=>s.tool==='inspect_spill')?
      agentSession({formulas:true,tools:[...agentExplanations,'inspect_spill']}):null;
    for(const [i,{tool,args}] of steps.entries()){
      status.textContent='Step '+(i+1)+' of '+steps.length+' · '+names[tool];
      await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
      if(!active())return;
      try{
        const output=tool==='explain_change'?await changeWorkerRead(args,baseline,task,phase=>{
          status.textContent='Step '+(i+1)+' · '+phase;
        }):tool==='investigate'?await workerToolRead(tool,args??{},{formulas:true,tools:investigationTools},ticket,signal,task.guard,statusUpdate=>{
          status.textContent='Step '+(i+1)+' · '+investigationProgress(statusUpdate);
        }):tool==='trace_issues'?await workerToolRead(tool,args??{},{formulas:true},ticket,signal,task.guard,phase=>{
          status.textContent='Step '+(i+1)+' · '+phase;
        }):tool==='check_excel'||tool==='check_links'?
          await workerToolRead(tool,args??{},{},ticket,signal,()=>agentRequire(active(),'Recipe stopped.'),({done,total})=>{
            status.textContent='Step '+(i+1)+' · Compared '+done+' of '+total+' date settings…';
          }):(agentExplanations.includes(tool)||tool==='inspect_spill'?reader:comparisons.includes(tool)?comparison:session).call(tool,args);
        if(!active())return;
        result.steps.push({tool,result:output});
      }
      catch(e){
        if(!active())return;
        refresh(draft.steps);
        message.textContent='Step '+(i+1)+' · '+e.message;return;
      }
    }
    draft.result=session.recipes.receipt(result.steps);mode('recipes');
  });
  add.disabled=draft.steps.length>=16;
  execute.disabled=save.disabled=files.disabled=!draft.steps.length;
  bottom(draft.steps.length+' of 16 steps · No edits or refresh.',save,files,execute);
}

function agentObservation({section,tool,data,index,args,note,jump,preview}){
  const table=(headers,rows)=>section.append(agentResultTable('Step '+(index+1)+' · '+agentStepNames[tool],headers,rows));
  const describe=text=>section.append(note(text));
  if(tool==='overview'){
    table(['Sheet','Range','Cells','Formulas','Errors'],data.items.map(s=>[s.sheet,s.used||'—',s.cells,s.formulas,s.errors]));
  }else if(tool==='read_record'){
    describe(agentRecordLabel(args)+' · '+data.sheet+' · Row '+data.row);
    table(['Field','Cell','Result'],data.cells.map(v=>[v.field,jump(v.address),agentCellLabel(v)]));
  }else if(['read_range','error_cells','find_cells'].includes(tool)){
    const cells=data.cells||data.items;
    if(cells.length)table(['Cell','Result','Type'],cells.map(v=>[jump(v.address),agentCellLabel(v),v.type]));
    else describe(data.total?'No more matches.':tool==='error_cells'?'No visible errors.':'No matching cells.');
  }else if(tool==='check_cells'||tool==='check_record'){
    if(tool==='check_record'){
      describe(agentRecordLabel(args)+' · '+(data.matches===1?data.sheet+' · Row '+data.row:
        data.matches?data.matches+' matches. Add another key field.':'No match for this exact key.'));
      if(data.matches!==1)return;
    }
    const rows=data.items.slice().sort((a,b)=>Number(a.passed)-Number(b.passed));
    table(['Cell','Expected','Actual','Result'],rows.map(item=>{
      const cell=item.actual;
      const value=cell.type==='blank'?'blank':cell.type==='error'?'error '+cell.value:
        JSON.stringify(cell.value)+(cell.clipped?' (truncated)':'');
      const state=element('span',item.passed?'aw-current':'aw-error',item.passed?'Pass':'Review');
      return [item.field?group(element('span','',item.field),jump(item.address)):jump(item.address),agentRuleCondition(item),value,state];
    }));
  }else if(tool==='check_rounding'){
    showRoundingStep(data,describe,table,jump);
  }else if(tool==='check_refresh'){
    describe((data.table||data.sheet)+' · '+data.passed+' of '+data.checked+' positions match including headers. '+
      data.rows+' saved rows, '+data.refreshedRows+' after a local calculation. '+data.errors+' query errors.');
    if(data.items.length)table(['Cell','Difference'],data.items.map(row=>[jump(row.address),row.kind]));
    if(data.next!=null)describe('More differences start at offset '+data.next+'.');
    section.append(preview());
  }else if(tool==='compare_range'){
    describe(data.range+' · '+rangeReviewRules[data.rule]+' · '+data.passed+' of '+data.checked+' cells passed.');
    describe(rangeReviewSummary(data));describe(rangeSavedSummary(data));
    if(data.items.length)table(['Cell','Change','Check',...(args.includeValues?['Earlier','Current']:[])],data.items.map(v=>[
      jump(v.address),rangeReviewLabel(v),v.passed?'Passed':'Review',...(args.includeValues?[rangeLiteral(v,false),rangeLiteral(v,true)]:[])]));
    if(data.next!=null)describe('More changes start at offset '+data.next+'.');
  }else if(tool==='explain_change'){
    describe(data.address+' · '+data.inputs+' changed inputs · '+data.combinations+' combinations matched in both workbooks.');
    describe(changeSavedSummary(data.savedResults));
    if(data.difference!=null)describe(data.earlier+' → '+data.current+' · difference '+data.difference+' · '+data.orders+' orders.');
    if(data.items.length)table(data.difference==null?['Input','Path']:['Input','Earlier','Current','Contribution','Restoring this input'],
      data.items.map(item=>data.difference==null?[jump(item.address),item.path.join(' → ')]:
        [jump(item.address),changeLiteralLabel(item,false),changeLiteralLabel(item,true),String(item.effect),String(item.reverted)]));
  }else if(tool==='compare_records'){
    showRevisionStep(data,describe,table,jump);
  }else if(tool==='reconcile_tables'){
    showReconciliationStep(data,describe,table,jump);
  }else if(tool==='check_table'){
    agentTableResults(section,data,jump,note);
    if(data.next)describe('More exceptions start at offset '+data.next+'.');
  }else if(tool==='suggest_checks'){
    describe(data.source+' · '+data.total+' suggestions · '+data.rows+' checked rows · '+data.omittedRows+' omitted. '+data.note);
    if(data.items.length)table(['Rule','Supporting rows','First exception'],data.items.map(row=>[
      agentRuleText(row.condition),row.matched+' of '+data.rows,row.first?jump(row.first):'—']));
  }else if(tool==='audit_formulas'){
    describe(data.range+' · '+data.formulas+' formulas · '+data.total+' possible exceptions. '+data.note);
    if(data.items.length)table(['Cell','Check','Matching neighbors'],data.items.map(item=>
      [jump(item.address),item.conflict?'Directions disagree':({missing:'Empty cell',constant:'Constant',inconsistent:'Different formula'})[item.kind],
        item.pairs.map(pair=>pair.join(' and ')).join(' / ')]));
  }else if(tool==='check_links'){
    describe(auditNumber(data.total)+' visible formulas with external references · '+auditNumber(data.files)+' workbooks. '+data.note);
    if(data.items.length)table(['Cell','Source'],data.items.map(v=>[jump(v.address),v.kind]));
    if(data.next!=null)describe('More matches start at offset '+data.next+'.');
  }else if(tool==='preview_links'){
    describe(auditNumber(data.sources)+' saved sources · '+auditNumber(data.values)+' inputs · '+auditNumber(data.rewritten)+' formulas to rewrite · '+auditNumber(data.unresolved)+' still linked.');
    if(data.effects)describe(auditNumber(data.effects.changed)+' visible results would change, including '+auditNumber(data.effects.downstream)+' downstream. '+auditNumber(data.effects.newErrors)+' new errors.');
    if(data.comparison)describe(linkComparisonText(data.comparison));
    describe(linkWarningText(data));describe(data.note);
  }else if(tool==='worksheet_links'){
    describe(data.sheets+' sheets · '+data.total+' links · '+auditNumber(data.formulas)+' distinct formulas. '+data.note);
    if(data.items.length)table(['Input','Used by','Formulas','First source range','Formula cell'],data.items.map(v=>[
      v.from,v.to,auditNumber(v.formulas),v.example.reads,jump(v.example.formula)]));
    if(data.partial)describe('Some references exceeded the analysis limits.');
  }else if(agentExplanations.includes(tool)){
    if(data.record)describe(agentRecordLabel(args)+' · '+data.field);
    section.append(group(jump(data.address),agentCellLabel(data.result)),element('code','aw-file-code',data.source));
    if(data.note)describe(data.note);
    if(data.inputs.length){
      table(['Input','Field','Value or dimensions'],data.inputs.map(input=>[
        input.result?jump(input.address):input.address,input.field||'—',
        input.result?agentCellLabel(input.result):input.rows+' × '+input.columns]));
      if(data.inputs.length<data.inputCount)describe('Showing the first '+data.inputs.length+' of '+data.inputCount+' inputs.');
    }
    if(data.items.length)table(['Step','Calculation','Result'],data.items.map((item,n)=>[
      (args.offset||0)+n+1,item.description,item.result??'—']));
    if(data.next!=null)describe('More steps start at offset '+data.next+'.');
  }else if(tool==='inspect_spill'){
    describe(spillHeadline(data));describe(data.note);
    section.append(group(jump(data.origin),element('small','',data.range||'')));
    if(data.space)describe('Empty space at '+data.space+'. Preview a move in Audit → Inspect spill.');
    else if(data.space===null)describe('No nearby space found. Choose a destination in Audit → Inspect spill.');
    if(data.items.length)table(['Obstruction','Location'],data.items.map(row=>[spillKinds[row.kind],jump(row.address)]));
  }else if(tool==='investigate'){
    section.append(investigationEvidence(data,jump));
  }else if(tool==='trace_issues'){
    describe(issueSummary(data));
    if(data.inputs?.length)table(['Shared input','Observed reads'],data.inputs.map(item=>[jump(item.address),issueInputDetail(item)]));
    if(data.partial)describe('Some cells or reads were outside this trace.');
    if(data.items.length)table([data.view==='group'?'Cell':'Start','Issue',data.view==='overview'?'Cells':'Links','Path'],data.items.map(row=>[
      jump(row.address),issueLabel(row),String(row.count??row.hops),issueRoute(row).join(' → ')]));
    describe(data.note);
  }else if(tool==='trace'){
    describe(data.start.address+' · '+agentDisplay(data.start));
    if(data.items.length)table(['Level','Formula','Reads'],data.items.map(v=>[v.depth,jump(v.formula),v.reads]));
    else describe('No visible references in this direction.');
    if(data.partial)describe('Some references are outside the trace limit.');
  }else if(tool==='column_profile'){
    describe(data.sheet+' · '+data.rows+' of '+data.visibleRows+' visible rows'+(data.sampled?' · sample':''));
    table(['Column','Valid','Empty','Errors','Distinct','Total'],data.columns.map(c=>[c.name,c.valid,c.empty,
      c.firstError?jump(c.firstError):c.errors,c.distinct,c.total==null?'—':Number(c.total.toPrecision(12))]));
  }else if(tool==='summarize'){
    const all=data.total==null?'—':Number(data.total.toPrecision(12));
    const filter=data.calculation?.where||args?.where;
    describe(data.source+' · '+data.measure+' · '+all+' from '+data.used+' of '+data.visibleRows+' visible rows'+
      (filter?' · '+filter.field+' = '+JSON.stringify(filter.equals):''));
    if(data.trend)describe('Strictly '+data.trend+' across '+data.groups+' dates or periods.');
    if(data.outliers)describe(data.outliers+' unusual groups across all results (1.5 × IQR).');
    if(data.items.length)table([data.by||'Group',data.measure,'Rows','First row'],
      data.items.map(row=>[row.label+(row.outlier?' · unusually '+row.outlier:''),row.value==null?'—':Number(row.value.toPrecision(12)),row.rows,jump(row.first)]));
    if(data.groups>data.items.length)describe('Showing '+data.items.length+' of '+data.groups+' groups.');
  }else if(tool==='check_excel'){
    describe(data.matched+' of '+data.checked+' formulas matched saved Excel values · '+data.dateOrder+' · '+data.calendar.toUpperCase());
    if(data.dateReview)describe(agentDateFinding(data));
    if(data.differences.length)table(['Cell','Difference'],data.differences.map(v=>[jump(v.address),v.kind]));
  }else if(tool==='sweep'){
    const line=agentRankingLine(data.comparisons,data.input);
    if(line)section.append(line);
    table([data.input,...data.watch],data.rows.map(row=>[row.value,...(row.issue?[row.issue]:row.outputs.map(agentCellLabel))]));
    if(data.notes[1])describe(data.notes[1]);
  }
  if(!['summarize','check_cells'].includes(tool)&&data.items&&data.total>data.items.length)describe('Showing '+data.items.length+' of '+data.total+' matches.');
}

function agentLinkedResults(){
  const entries=[],scope=agentScope();
  for(const i of scope.tabs()){
    const sheet=book.sheets[i];
    const visible=([l,t,r,d])=>scope.visibleRange(auditId(i,l,t),auditId(i,r,d));
    if(sheet.query?.source==='transform'&&visible([0,0,sheet.query.width-1,sheet.query.height-1])){
      entries.push({args:{sheet:sheet.name},title:sheet.name+' · Worksheet',active:sheet===current()&&!tableAt()});
    }
    for(const t of sheet.tables||[])if(t.queryName&&visible(t.range)){
      entries.push({args:{table:t.name},title:sheet.name+' · Table '+t.name,active:t===tableAt()});
    }
  }
  return entries;
}
