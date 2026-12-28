'use strict';
function agentDisplay(value){
  if(value.type==='blank')return 'Blank';
  if(value.type==='text'&&value.value==='')return 'Empty text';
  if(value.type==='boolean')return value.value?'TRUE':'FALSE';
  return value.display||String(value.value);
}
function agentCellLabel(v){
  const text=element('span','aw-value',agentDisplay(v));
  if(v.type==='error')text.classList.add('aw-error');
  if(v.type==='number'){
    text.title=String(v.value);
    if(text.title!==text.textContent)text.setAttribute('aria-label',text.textContent+' ('+text.title+')');
  }
  return text;
}
function agentResultTable(label,headings,rows){
  const wrap=element('div','aw-table'),table=element('table');
  table.setAttribute('aria-label',label);
  const head=table.createTHead().insertRow(),body=table.createTBody();
  for(const title of headings){
    const th=element('th');th.scope='col';th.append(title);head.append(th);
  }
  for(const values of rows){
    const tr=body.insertRow();
    for(const value of values){
      const cell=tr.insertCell();
      if(value instanceof Node)cell.append(value);else cell.textContent=value;
    }
  }
  wrap.append(table);return wrap;
}
function agentField(title,control){
  const label=element('label','aw-field');
  label.append(element('span','',title),control);return label;
}
function agentNumber(text){
  const s=text.trim(),p=s.endsWith('%');
  const value=p?Number(s.slice(0,-1))/100:Number(s);
  agentRequire(/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?%?$/i.test(s)&&Number.isFinite(value),
    'Enter a number or percentage, for example 250 or 7.5%.');
  return value;
}
function agentSelectedInputs(scope){
  const result={input:'',outputs:[],values:[],saved:false};
  let point;
  try{point=scope.at(book.index,a.x,a.y)}catch{return result}
  const hints=agentScenarios(scope,point.i);
  const selected=hints.find(h=>h.input===point.address||h.watch.includes(point.address));
  if(selected)return {input:selected.input,values:selected.values,outputs:selected.watch,saved:true};
  const formula=model.inputs[point.i].get(point.id%tabStride)?.startsWith('=');
  if(formula)result.outputs=[point.address];else result.input=point.address;
  // Suggest nearby references without writing anything to the workbook.
  if(model.inputs.reduce((n,tab)=>n+tab.size,0)>25000)return result;
  const direction=formula?'precedents':'dependents';
  for(const edge of traceLevels(point.id,direction,1,scope.visibleId,scope.visibleRange).edges){
    if(formula&&edge.first!==edge.last)continue;
    const id=formula?edge.first:edge.owner,{i,x,y}=auditPoint(id);
    if(!scope.visible(i,x,y))continue;
    const address=agentAddress(i,x,y);
    if(formula){
      try{agentInput(scope,address,0);result.input=address;break}catch{continue}
    }else if(!result.outputs.includes(address)&&model.getCell(i,y+1,x+1)?.type===1){
      result.outputs.push(address);
      if(result.outputs.length===3)break;
    }
  }
  return result;
}

function agentWorkbench(start='inspect',options={}){
  const session=agentSession(),scope=agentScope(),selected=agentAddress(book.index,a.x,a.y),ticket=agentRevision();
  const {dialog,form,heading,content,footer,open,message}=panel('Agent workbench',null);
  dialog.classList.add('agent-workbench');
  form.onsubmit=e=>e.preventDefault();
  const context=element('small','aw-context',book.name+'  /  '+selected);
  context.title=context.textContent;heading.after(context);
  const nav=element('div','aw-modes'),view=element('div','aw-view');
  nav.setAttribute('role','group');nav.setAttribute('aria-label','Agent task');
  content.append(nav,view);
  const close=action('Close agent',()=>dialog.close(),'outline');
  const modes=new Map(),draft={rangeTour:options.rangeTour===true,encore:options.encore===true,changeEarlier:options.changeEarlier,marquee:options.marquee===true,receiptGuide:options.receiptGuide===true,earlier:options.versionBefore,rounding:options.rounding},views={inspect,issues,investigate,rounding,versions,rangeCompare,changes,questions,column,record,dates:calendarCheck,asOf,compare,goal,patterns,tables,reconcile,files,refresh,sources,commands,recipes,importPlan};
  if(options.issueBasis)draft.traceOptions={basis:options.issueBasis};
  if(options.issueTour===true)draft.issueTour=true;
  if(options.investigationTour===true)draft.investigationTour=true;
  if(options.nightfall===true)draft.changedResult=nightfallComparison(selected);
  if(options.historyRange)draft.rangeReview={range:options.historyRange};
  if(options.targetTour===true&&draft.encore)draft.changedResult={address:selected,intent:{goal:1200,relation:'at_least'}};
  for(const [id,label,symbol] of [['inspect','Inspect','Search'],['compare','Compare inputs','ChartColumn'],
    ['goal','Goal Seek','ListChecks'],['patterns','Formula check','Search'],['recipes','Recipes','ListRestart'],['importPlan','Review proposal','FileJson']]){
    const btn=action(label,()=>mode(id),'',symbol);
    nav.append(btn);modes.set(id,btn);
  }
  const defaults={};
  let task,reviewSource,compareState,goalState,proposalText='',turn=0,fileRun;
  dialog.addEventListener('close',()=>{fileRun?.abort();fileRun=null});
  const subtitle=title=>element('h3','',title);
  function bottom(note,...buttons){
    footer.replaceChildren(element('small','aw-note',note),...buttons);
  }
  function reset(){
    fileRun?.abort();fileRun=null;
    turn++;message.textContent='';view.replaceChildren();view.scrollTop=0;
    bottom('Runs locally in Blood. No file is sent or refreshed.',close);
  }
  function mode(id){
    reset();task=id;
    for(const [name,btn] of modes)btn.setAttribute('aria-pressed',String((id==='tables'||id==='files'||id==='reconcile'||id==='rounding'?'recipes':id==='dates'||id==='asOf'||id==='refresh'||id==='sources'||id==='commands'||id==='column'||id==='record'||id==='versions'||id==='rangeCompare'||id==='issues'||id==='investigate'||id==='changes'||id==='questions'?'inspect':id)===name));
    try{views[id]()}catch(error){message.textContent=error.message}
  }
  function run(label,fn,style='primary',image='Play'){
    const btn=action(label,async()=>{
      const cycle=turn;message.textContent='';btn.disabled=true;
      try{await fn()}
      catch(error){if(cycle===turn)message.textContent=error.message}
      finally{btn.disabled=false}
    },style,image);
    return btn;
  }
  // Show the worksheet's own heading and keep the exact address in view.
  function caption(address){
    const {i,x,y}=scope.point(address),s=book.sheets[i],table=tableAt(x,y,s);
    const row=table?table.range[1]:y-1;
    if(row<0||row===y||table?.header===false||!scope.visible(i,x,row))return address;
    const label=model.getCell(i,row+1,x+1);
    if(label?.type!==2||!label.text||label.text.length>52||
      !table&&!sheetCellStyle(s,x,row).bold&&!s.merges?.some(m=>inRect(x,row,m)))return address;
    const node=element('span','aw-caption',label.text);
    node.append(element('small','',address));
    return node;
  }
  function changeLabel({address,before,after},test){
    if(before.type!=='number'||after.type!=='number')return '—';
    const {i,x,y}=scope.point(address),style=sheetCellStyle(book.sheets[i],x,y);
    const delta=after.value-before.value;
    if(!Number.isFinite(delta))return '—';
    if(delta===0)return '0';
    const tag=transformCell(book,test,i,x,y)[0],number=Math.abs(delta);
    const text=tag==='d'||tag==='t'?Number(number.toPrecision(7))+(number===1?' day':' days'):
      renderedValue(String(Number(number.toPrecision(8))),number,style);
    const percent=/^0+(?:\.0+)?%$/.test(decimalFormat(style));
    const shown=percent&&text.endsWith('%')?text.slice(0,-1)+' pp':text;
    const label=element('span','aw-delta',(delta>0?'+':'−')+shown);
    label.title=percent?Number((delta*100).toPrecision(8))+' percentage points':String(delta);return label;
  }
  function jump(address){
    return run(address,()=>{
      const point=scope.point(address);
      jumpAuditCell(point.id);dialog.close();
    },'aw-ref','');
  }
  function note(text){return element('p','aw-explain',text)}
  function jumpList(title,items){
    const table=agentResultTable(title,['Cell','Result'],items.map(item=>[jump(item.address),agentCellLabel(item)]));
    view.append(subtitle(title),table);
  }
  function patterns(){
    agentPatternPanel({session,scope,view,draft,run,mode,note,subtitle,jump,bottom,message,addresses,one,showReview});
  }
  function tables(){
    agentTablePanel({session,scope,view,draft,run,mode,note,subtitle,jump,bottom,message});
  }
  function rounding(){
    roundingPanel({session,scope,view,draft,run,mode,note,subtitle,jump,bottom,message,one,showReview});
  }
  function reconcile(){
    agentReconcilePanel({session,scope,dialog,view,draft,run,mode,note,subtitle,jump,bottom,message});
  }
  function files(){
    fileRun=new AbortController();
    agentFilePanel({session,view,draft,run,mode,note,subtitle,bottom,message,signal:fileRun.signal});
  }
  function commands(){
    fileRun=new AbortController();
    agentCommandPanel({view,draft,mode,run,note,subtitle,jump,bottom,message,dialog,showReview,signal:fileRun.signal});
  }
  function sources(){
    fileRun=new AbortController();
    agentLinkPanel({session,scope,view,draft,mode,run,note,subtitle,jump,bottom,message,dialog,signal:fileRun.signal});
  }
  function refresh(){
    fileRun=new AbortController();
    agentRefreshPanel({session,view,draft,run,mode,note,subtitle,jump,bottom,message,dialog,changeLabel,signal:fileRun.signal});
  }
  function questions(){
    fileRun=new AbortController();
    agentAskPanel({scope,view,draft,run,mode,note,subtitle,jump,bottom,message,showReview,dialog,signal:fileRun.signal});
  }
  function record(){
    agentRecordPanel({session,scope,view,draft,run,mode,note,subtitle,jump,bottom,message,showReview});
  }
  function column(){
    agentColumnPanel({view,scope,draft,run,mode,note,subtitle,bottom,message,showReview});
  }
  function investigate(){
    fileRun=new AbortController();
    agentInvestigationPanel({scope,selected,view,draft,run,mode,note,subtitle,jump,bottom,message,showReview,ticket,dialog,signal:fileRun.signal});
  }
  function issues(){
    fileRun=new AbortController();
    agentIssuePanel({scope,selected,view,draft,run,mode,note,subtitle,jump,bottom,message,showReview,ticket,dialog,signal:fileRun.signal});
  }
  function rangeCompare(){
    fileRun=new AbortController();
    agentRangePanel({session,scope,selected,view,draft,run,mode,note,subtitle,jump,bottom,message,ticket,signal:fileRun.signal});
  }
  function changes(){
    fileRun=new AbortController();
    agentChangePanel({session,scope,selected,view,draft,run,mode,note,subtitle,jump,bottom,message,showReview,ticket,signal:fileRun.signal});
  }
  function versions(){
    const cycle=turn;
    agentVersionPanel({session,scope,view,draft,run,mode,note,subtitle,jump,bottom,message,showReview,
      active:()=>dialog.open&&cycle===turn});
  }
  function recipes(){
    const cycle=turn;
    fileRun=new AbortController();
    agentRecipePanel({session,selected,view,draft,run,mode,note,subtitle,jump,bottom,message,ticket,signal:fileRun.signal,
      active:()=>dialog.open&&cycle===turn});
  }
  function inspect(){
    const data=session.call('overview',{limit:32});
    const live=element('div','aw-section'),cards=element('div','aw-actions');
    const title=group(subtitle('Workbook check'),element('div','grow'),
      element('small','aw-tag',data.dateSystem+' dates · '+data.dateOrder+' · '+data.calendar.toUpperCase()));
    const contents=agentResultTable('Visible sheets',['Sheet','Used range','Cells','Formulas','Errors'],
      data.items.map(s=>[s.sheet,s.used||'—',auditNumber(s.cells),auditNumber(s.formulas),
        element('span',s.errors?'aw-error':'',auditNumber(s.errors))]));
    live.append(title,contents);
    if(data.next)live.append(note('Showing the first '+data.next+' of '+auditNumber(data.total)+' visible worksheets.'));
    const errors=session.call('error_cells',{limit:16});
    cards.append(
      run('Ask Khartoum',()=>mode('questions'),'primary','Search'),
      run('Investigate workbook',()=>mode('investigate'),'outline','Search'),
      run('Tool session',()=>mode('commands'),'outline','SquareTerminal'),
      run('Trace issues',()=>mode('issues'),'outline','ListTree'),
      run('Trace selected cell',()=>trace('precedents'),'outline','ListTree'),
      run('Find dependents',()=>trace('dependents'),'outline','ArrowRightLeft'),
      run('Analyze data',()=>{analyzeDataPanel();dialog.close()},'outline','ChartNoAxesCombined'),
      run('Check table',()=>mode('tables'),'outline','ListChecks'),
      run('Compare a range',()=>mode('rangeCompare'),'outline','ArrowLeftRight'),
      run('Explain a change',()=>mode('changes'),'outline','ChartColumn'),
      run('Compare records',()=>mode('versions'),'outline','ArrowLeftRight'),
      run('Reconcile tables',()=>mode('reconcile'),'outline','ArrowRightLeft'),
      run('Check rounding',()=>mode('rounding'),'outline','ListChecks'),
      run('Column profile',()=>{const source=profileRangeSelection();dialog.close();columnProfilePanel(source)},'outline','ChartColumn')
    );
    if(scope.tabs().some(i=>book.sheets[i].tables?.length))cards.append(
      run('Find record',()=>mode('record'),'outline','Search'),run('Add calculated column',()=>mode('column'),'outline','SquareFunction'));
    if(auditSource(auditId()))cards.append(run('Explain formula',()=>{dialog.close();openExplanation()},'outline','BookOpenText'));
    if(workbookSnapshots.has(book))cards.append(run('Review saved sources',()=>mode('sources'),'outline','FileClock'));
    if(agentLinkedResults().length)cards.append(run('Preview refresh',()=>{
      draft.refreshFrom='inspect';mode('refresh');
    },'outline','RefreshCw'));
    if(importBaselines.has(importChecks.get(book))){
      const stats=session.call('check_excel');
      const msg=auditNumber(stats.matched)+' of '+auditNumber(stats.checked)+' visible formulas match saved Excel results.';
      live.append(note(msg));
      cards.append(run('Check date settings',()=>mode('dates'),'outline','FileClock'),
        run('Check a reporting date',()=>mode('asOf'),'outline','FileClock'));
    }
    live.append(cards);view.append(live);
    if(errors.total){
      jumpList('Errors · '+auditNumber(errors.total),errors.items);
      if(errors.next)view.append(note('Showing the first 16 errors. Open Audit for the full list.'));
    }else{
      view.append(note('No errors found in visible cells. Click an address in a trace to inspect its source.'));
    }
    for(const item of data.items)if(item.scenarios?.length){
      const bar=element('div','aw-scenarios');
      bar.append(subtitle('Saved comparisons · '+item.sheet));
      for(const hint of item.scenarios)bar.append(run('Compare '+hint.input,async()=>{
        compareState={input:hint.input,values:hint.values.join(', '),watch:hint.watch.join(', '),saved:true};
        mode('compare');if(hint.watch.length)await evaluateComparison();
      },'outline','ChartColumn'));
      view.append(bar);
    }
    function trace(direction){
      const data=session.call('trace',{address:selected,direction,depth:2,limit:30});
      reset();const inputs=direction==='precedents';
      view.append(subtitle(data.start.address+'   ·   '+agentDisplay(data.start)),
        note(inputs?'Cells and ranges used by the selection, up to two levels deep.':'Formulas that use the selection, up to two levels deep.'));
      if(data.items.length)view.append(agentResultTable('Formula trace',['Level','Formula','Reads'],
        data.items.map(e=>[e.depth,jump(e.formula),e.reads.includes(':')?e.reads:jump(e.reads)])));
      else view.append(note('No visible references found in this direction.'));
      if(data.partial)view.append(note('This trace is limited to available cells and the first 30 links.'));
      bottom('References include direct references in inactive formula branches.',action('Back to workbook check',()=>mode('inspect'),'outline','ArrowLeft'));
    }
  }
  function asOf(){
    fileRun=new AbortController();
    agentClockPanel({ticket,scope,draft,signal:fileRun.signal,dialog,view,mode,run,note,subtitle,jump,bottom,message});
  }
  function calendarCheck(){
    const cycle=turn;
    fileRun=new AbortController();
    agentDatePanel({ticket,signal:fileRun.signal,dialog,view,mode,note,subtitle,jump,bottom,message,active:()=>dialog.open&&cycle===turn});
  }

  function addresses(value){
    // Sheet names may contain spaces, bangs and commas. A doubled quote
    // inside a quoted sheet name is a literal apostrophe.
    const items=[];let quoted=false,first=0;
    for(let j=0;j<=value.length;j++){
      if(value[j]==="'"){
        if(quoted&&value[j+1]==="'"){j++;continue}
        quoted=!quoted;
      }
      if(j===value.length||!quoted&&/[,;\n]/.test(value[j])){
        const v=value.slice(first,j).trim();first=j+1;
        if(v)items.push(v.includes('!')?v:quoteSheet(current().name)+'!'+v);
      }
    }
    agentRequire(!quoted,'Close the quotes around the worksheet name.');
    return items;
  }
  function one(value){
    const list=addresses(value);
    agentRequire(list.length===1,'Enter one cell address, such as B5.');
    return list[0];
  }
  function entry(label,key,state,placeholder,clear){
    const control=textInput(label,state[key]||'');control.placeholder=placeholder;
    control.spellcheck=false;
    control.oninput=()=>{state[key]=control.value;message.textContent='';clear?.()};
    return agentField(label,control);
  }
  function initial(){return defaults.selection??=agentSelectedInputs(scope)}
  let comparison;
  function compare(){
    if(!compareState){
      const {input,values,outputs,saved}=initial();
      compareState={input,values:values.join(', '),watch:outputs.join(', '),saved};
    }
    const state=compareState;
    const header=group(subtitle('Try different values for one input'),element('div','grow'),element('small','aw-tag','Up to 12 options'));
    const fields=element('div','aw-fields'),results=element('div','aw-results');
    const clear=()=>{state.saved=false;state.rows=null;turn++;results.replaceChildren();help.textContent=standard};
    const standard='Enter one to eight result cells. Separate addresses with commas and include the sheet name for other tabs.';
    const help=note(state.saved?'Loaded the values and result cells from saved Excel scenarios.':standard);
    fields.append(entry('Input cell','input',state,'B5',clear),entry('Values to compare','values',state,'0, 100, 250, 500',clear),
      entry('Watch cells','watch',state,'D8, F8, H8',clear));
    const calculate=run('Run comparison',evaluateComparison,'primary','Play');
    view.append(header,fields,help,results);
    bottom('Every option starts from the open workbook. Choose a row to review its effect.',close,calculate);
    comparison={state,results,calculate};
    if(state.rows)drawComparison();
  }
  function drawComparison(){
    const {state,results}=comparison,{rows,addresses,input,current,notes}=state.rows;
    const title='Comparison · '+input;
    const keep=run('Add to recipe',()=>{
      const step={tool:'sweep',args:{input,values:rows.map(row=>row.value),watch:addresses}};
      draft.steps=agentDraftSteps(session,{format:session.recipes.format,steps:[...(draft.steps||[]),step]});
      draft.result=null;mode('recipes');
    },'outline','ListRestart');
    results.replaceChildren(group(subtitle(title),element('div','grow'),keep));
    const table=agentResultTable(title,[caption(input),...addresses.map(caption),'Review'],rows.map(row=>{
      const inputPoint=scope.point(input),style=sheetCellStyle(book.sheets[inputPoint.i],inputPoint.x,inputPoint.y);
      const first=element('span','aw-choice',renderedValue(String(row.value),row.value,style));
      if(row.value===current)first.append(element('small','aw-current','Current'));
      if(row.issue)return [first,...addresses.map(()=>''),row.issue];
      const review=row.value===current?'—':run('Review '+row.value,()=>{
        const next=session.call('preview_inputs',{edits:[{address:input,value:row.value}],watch:addresses});
        showReview(next.proposal);
      },'outline','ArrowRight');
      return [first,...row.outputs.map(agentCellLabel),review];
    }));
    for(const tr of table.querySelectorAll('tbody tr'))if(tr.querySelector('.aw-current'))tr.classList.add('aw-existing');
    for(const [n,row] of rows.entries()){
      const tr=table.querySelector('tbody').rows[n];
      if(row.issue){
        for(let k=0;k<addresses.length;k++)tr.deleteCell(1);
        tr.cells[1].colSpan=addresses.length+1;tr.cells[1].classList.add('aw-error');
      }else if(row.newErrors){
        tr.cells[0].append(element('small','aw-error',auditNumber(row.newErrors)+' new errors'));
      }
    }
    const summary=agentRankingLine(agentRankComparisons(agentWatch(scope,addresses),rows),input);
    if(summary)results.append(summary);
    results.append(table);if(notes[1])results.append(note(notes[1]));
  }
  async function evaluateComparison(){
    const {state,results,calculate}=comparison;
    const input=one(state.input),watch=addresses(state.watch);
    const values=[...new Set(state.values.split(/[;,\s]+/).filter(Boolean).map(agentNumber))];
    agentRequire(values.length&&values.length<=12,'Enter one to twelve numbers separated by commas.');
    agentRequire(watch.length&&watch.length<=8,'Choose one to eight cells to watch.');
    const request=++turn;
    const status=note('Calculating…');status.setAttribute('role','status');
    results.replaceChildren(status);calculate.disabled=true;
    const rows=[];let summary;
    try{
      for(const value of values){
        status.textContent='Calculating '+(rows.length+1)+' of '+values.length+' in Blood…';
        await new Promise(resolve=>requestAnimationFrame(resolve));
        if(request!==turn||!dialog.open)return;
        summary=session.call('sweep',{input,values:[value],watch});
        rows.push(...summary.rows);
      }
      state.rows={input:summary.input,current:summary.current,addresses:summary.watch,rows,notes:summary.notes};
      drawComparison();
    }catch(error){
      if(request===turn){message.textContent=error.message;results.replaceChildren()}
    }finally{calculate.disabled=false}
  }
  function goal(){
    if(!goalState){
      const {input,outputs}=initial();
      goalState={input,output:outputs[0]||'',goal:'',watch:outputs.slice(1).join(', ')};
    }
    const fields=element('div','aw-fields'),options=element('div','aw-fields aw-extra');
    fields.append(entry('Change input','input',goalState,'C3'),entry('Formula cell','output',goalState,'E3'),
      entry('Target value','goal',goalState,'120'));
    options.append(entry('Also watch (optional)','watch',goalState,'B7, G15'));
    const solve=run('Find input',()=>{
      const input=one(goalState.input),output=one(goalState.output);
      const value=agentNumber(goalState.goal),watch=addresses(goalState.watch);
      agentRequire(watch.length<=7,'Choose up to seven additional result cells.');
      const result=session.call('goal_seek',{input,output,goal:value,...(watch.length?{watch}:{})});
      showReview(result.proposal);
    },'primary','Play');
    view.append(subtitle('Find the input that reaches a target'),fields,options,
      note('Choose an existing number to change and a formula to solve. Blood checks the result and the input’s validation rules.'));
    bottom('You can review the calculation before applying the change.',close,solve);
  }
  function importPlan(){
    const box=textInput('Proposal JSON',proposalText,'textarea');
    box.className='aw-json';box.spellcheck=false;box.maxLength=65536;
    box.placeholder='Paste an input or formula repair proposal here or drop a JSON file.';
    const picker=element('input');picker.type='file';picker.accept='.json,application/json';picker.hidden=true;
    const choose=run('Open proposal…',()=>picker.click(),'outline','FileUp');
    const inspect=run('Check proposal',()=>showReview(readAgentPlan(box.value)),'primary','ListChecks');
    inspect.disabled=!box.value.trim();
    function changed(){proposalText=box.value;inspect.disabled=!box.value.trim();message.textContent=''}
    async function read(file){
      if(!file)return;
      try{
        agentRequire(file.size<=65536,'Open a JSON proposal up to 64 KiB.');
        const data=await file.text();
        if(!box.isConnected)return;
        box.value=data;changed();inspect.focus();
      }catch(error){message.textContent=error.message}
      finally{picker.value=''}
    }
    picker.onchange=()=>read(picker.files[0]);
    box.ondragover=e=>e.preventDefault();
    box.ondrop=e=>{e.preventDefault();e.stopPropagation();read(e.dataTransfer.files[0])};
    box.oninput=changed;
    view.append(subtitle('Review a proposal from an agent'),note('Open a proposal from a comparison, record, Goal Seek, formula repair or calculated column. Khartoum checks the workbook, inputs and watched results.'),
      box,picker);
    bottom('Khartoum rebuilds column and repair formulas from the open workbook.',choose,inspect);
  }
  function showReview(plan,checks){
    agentRequire(plan,'The requested values are already in this workbook.');
    const review=reviewAgentPlan(plan);
    if(checks)review.requirement={job:{format:session.recipes.format,steps:agentDraftSteps(session,checks,true)}};
    reviewSource=task;reset();
    const n=review.column?1:review.repairs?review.inputs.length:review.inputs.filter(e=>e.before.value!==e.after.value).length;
    const unit=review.column?'column':(review.repairs?'formula':'input')+(n===1?'':'s');
    const header=group(subtitle('Review changes'),element('div','grow'),element('span','aw-ready','Recalculated in Blood'));
    const counts=element('div','aw-counts');
    for(const [label,value] of [[review.column?'Data rows':review.repairs?'Formulas to repair':'Inputs to change',review.column?review.trial.rows:n],[review.repairs?'Visible results changed':'Visible cells changed',review.changed],
      ['New errors',review.newErrors],['Errors cleared',review.clearedErrors]]){
      const part=element('div');
      part.append(element('span','',label),element('b',label==='New errors'&&value?'aw-error':'',auditNumber(value)));
      counts.append(part);
    }
    const table=(name,list)=>agentResultTable(name,['Cell','Now','Proposed','Change'],list.map(item=>{
      const before=agentCellLabel(item.before),after=agentCellLabel(item.after);
      if(item.before.value!==item.after.value||item.before.type!==item.after.type)after.classList.add('aw-changed');
      return [caption(item.address),before,after,changeLabel(item,review.trial.test)];
    }));
    const conditions=element('div','aw-plan-checks');
    view.append(header,counts,conditions);
    if(review.trial.record){
      const {request,record}=review.plan;
      view.append(subtitle('Matched record'),note(agentRecordLabel(request)+' · '+record.sheet+' · Row '+record.row),
        agentResultTable('Matching keys',['Field','Cell','Exact key'],record.keyFields.map((k,j)=>
          [k.field,k.address,JSON.stringify(request.keys[j].equals)])));
      if(request.output)view.append(note('Solve for '+request.input+' to reach '+request.output+' = '+request.goal+'.'));
    }
    if(review.column)agentColumnReview({view,review,subtitle,note});
    else if(review.repairs){
      const changes=agentResultTable('Formula repairs',['Cell','Current and proposed formulas','Matching neighbors'],
        review.inputs.map(({address,before,after},index)=>{
          const edit=review.plan.edits[index];
          return [caption(address),agentFormulaChange(edit,before,after),evidenceLabel(edit.neighbors)];
        }));
      changes.classList.add('aw-repairs');
      view.append(subtitle('Formula repairs'),note('Check each replacement, including any intentional overrides.'),changes);
    }else view.append(subtitle('Input changes'),table('Input changes',review.inputs));
    if(review.outputs.length)view.append(subtitle('Watched results'),table('Watched results',review.outputs));
    const seen=new Set([...review.inputs,...review.outputs].map(e=>e.address));
    const others=review.sample.filter(e=>!seen.has(e.address));
    if(others.length){
      const details=element('details','aw-more');
      details.append(element('summary','',review.changed>review.sample.length?
        'Other changes · sample of '+others.length:'Other changes · '+others.length),table('Other changes',others));
      view.append(details);
    }
    const back=action('Back',()=>mode(reviewSource),'outline','ArrowLeft');
    const save=run('Save proposal',()=>download('Khartoum.khplan.json',JSON.stringify(review.plan,null,2)+'\n','application/json'),'outline','FileDown');
    const apply=run('Apply '+n+' '+unit,()=>{
      const written=applyAgentPlan(review);
      dialog.close();
      if(review.column)jumpAuditCell(auditId(review.trial.i,review.trial.x,review.trial.top));
      notice('Applied '+written+' '+unit+' · Undo to restore the previous values');
    },'primary','Check');
    const ack=review.newErrors?checkBox('I’ve reviewed the new errors',false):null;
    const update=()=>{
      apply.disabled=!!(ack&&!ack.el.checked)||!!(review.requirement&&!review.requirement.results?.after.checks.ok);
    };
    if(ack){ack.el.onchange=update;view.append(ack.row)}
    agentPlanPanel({review,session,draft,host:conditions,update,message});
    update();
    bottom(review.notes[1]||'Apply changes only to this workbook. Undo restores every edit in one step.',back,save,apply);
    back.focus();
  }
  dialog.addEventListener('close',()=>{turn++},{once:true});
  mode(start);open(modes.get(start==='tables'||start==='reconcile'||start==='rounding'?'recipes':start==='dates'||start==='refresh'||start==='sources'||start==='commands'||start==='column'||start==='record'||start==='versions'||start==='issues'||start==='changes'||start==='questions'?'inspect':start));
}
