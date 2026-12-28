'use strict';
function agentRuleText({field,rule,left,right,value,tolerance}){
  const sign={sum:'+',product:'×',difference:'−'};
  if(left)return field+' = '+left+(right?' '+sign[rule]+' '+right:'')+(tolerance!=null?' ± '+tolerance:'');
  if(value!=null)return field+(rule==='minimum'?' ≥ ':' ≤ ')+value;
  return field+' · '+agentTableRules[rule];
}
function agentTableResults(parent,data,jump,note){
  const {source,rows,total,affected,omittedRows,visibleOnly}=data;
  const summary=source+' · '+auditNumber(rows)+' rows checked'+(visibleOnly?' · '+auditNumber(omittedRows)+' omitted':'');
  const line=element('p','aw-verdict'+(data.ok?'':' aw-failed'),data.passed+' of '+data.checked+' table rules passed'+
    (data.ok?'':' · '+auditNumber(total)+(total===1?' exception in ':' exceptions in ')+auditNumber(affected)+(affected===1?' row':' rows')));
  line.setAttribute('role','status');
  parent.append(line,note(summary));
  const list=agentResultTable('Table rule results',['Rule','Rows passed','Result'],data.rules.map((r,i)=>[
    (i+1)+'. '+agentRuleText(r),auditNumber(rows-r.failedRows)+' of '+auditNumber(rows),
    element('span',r.passed?'aw-current':'aw-error',r.passed?'Pass':auditNumber(r.failedRows)+' to review')]));
  parent.append(list);
  if(!data.items.length)return;
  const scope=agentScope();
  const detail=agentResultTable('Table exceptions',['Cell','Value','Rule','Compare with'],data.items.map(({rule,address,reads})=>{
    const links=element('div','aw-compare-links');
    for(const ref of reads)links.append(jump(ref));
    return [jump(address),agentCellLabel(agentValue(scope.point(address))),rule,reads.length?links:'—'];
  }));
  parent.append(detail);
}

function agentTablePanel({session,scope,view,draft,run,mode,note,subtitle,jump,bottom,message}){
  const state=draft.tableChecks??=(()=>{
    const single=a.x===b.x&&a.y===b.y,table=tableAt();
    const addr=quoteSheet(current().name)+'!'+selectionAddress(single?regionAround():rect());
    const same=table&&(single||table.range.every((v,i)=>v===rect()[i]));
    return {label:same?table.name:addr,visibleOnly:false,choices:[],columns:[]};
  })();
  const back=action('Back to recipes',()=>mode('recipes'),'outline','ArrowLeft');
  function show(args,offset=0){
    const result=session.call('check_table',{...args,offset});
    view.replaceChildren(subtitle('Table check'));
    view.scrollTop=0;
    agentTableResults(view,result,jump,note);
    if(offset||result.next){
      const prev=run('Previous',()=>show(args,Math.max(0,offset-12)),'outline','ArrowLeft');
      const next=run('Next',()=>show(args,result.next),'outline','ArrowRight');
      prev.disabled=!offset;next.disabled=!result.next;
      const row=group(element('small','aw-hint','Exceptions '+(offset+1)+'–'+(offset+result.items.length)+' of '+auditNumber(result.total)),
        element('div','grow'),prev,next);
      row.classList.add('aw-page');view.append(row);
      if(offset)row.scrollIntoView({block:'nearest'});
    }
    const edit=action('Edit rules',()=>mode('tables'),'outline','ArrowLeft');
    const add=run('Add to recipe',()=>{
      const step={tool:'check_table',args};
      draft.steps=agentDraftSteps(session,{format:session.recipes.format,steps:[...(draft.steps||[]),step]});
      draft.result=null;mode('recipes');
    },'primary','ListRestart');
    bottom('The recipe keeps the rules you chose and checks all rows again.',edit,add);
    edit.focus();
  }
  const title=group(subtitle('Check a table'),element('div','grow'),element('span','aw-tag','Up to 16 rules'));
  const input=textInput('Table or headed range',state.label);
  input.spellcheck=false;input.autocomplete='off';
  const visibility=checkBox('Visible rows only',state.visibleOnly);
  const load=run('Find rules',()=>read(),'outline','Search');
  const source=element('div','aw-rule-source');
  source.append(agentField('Table or headed range',input),visibility.row,load);
  const body=element('div','aw-rule-body'),status=element('small','aw-hint');
  status.setAttribute('role','status');
  view.append(title,source,body);
  const chosen=()=>state.choices.filter(item=>item.selected).map(item=>item.condition);
  const execute=run('Run checks',()=>show({...state.source,rules:chosen()}));
  function update(){
    const n=chosen().length;
    execute.disabled=!n;
    status.textContent=n+' of 16 rules selected';
    for(const el of body.querySelectorAll('input[type="checkbox"]'))el.disabled=n>=16&&!el.checked;
  }
  function stale(){
    body.replaceChildren(note('Choose Find rules to read the column headings and look for patterns.'));
    message.textContent='';execute.disabled=true;
    bottom('Use a named table or include the header row in the range.',back,execute);
  }
  input.oninput=visibility.el.onchange=stale;
  input.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();e.stopPropagation();load.click()}};
  function read(){
    stale();
    const raw=input.value.trim();
    const spec=raw.includes('!')?{range:raw}:raw.includes(':')||isA1Address(raw)?
      {range:quoteSheet(current().name)+'!'+raw}:{table:raw};
    if(visibility.el.checked)spec.visibleOnly=true;
    const data=agentTableSource(scope,spec);
    const hints=agentTableHints(data,{...spec,limit:32});
    // Manual choices survive a repeat check of the same data. A different
    // source starts with no rules selected, even if its headers look alike.
    const previous=JSON.stringify(state.source)===JSON.stringify(spec)?state.choices:[];
    const choices=hints.items.map(item=>({...item,selected:previous.some(row=>row.selected&&
      JSON.stringify(row.condition)===JSON.stringify(item.condition))}));
    for(const item of previous)if(item.manual&&!choices.some(row=>JSON.stringify(row.condition)===JSON.stringify(item.condition)))
      choices.push(item);
    Object.assign(state,{label:raw,visibleOnly:!!spec.visibleOnly,source:spec,choices,total:hints.total,
      rows:hints.rows,omitted:hints.omittedRows,columns:data.input.columns,
      column:data.input.columns[data.input.i===book.index?data.input.xs.indexOf(a.x):-1]||data.input.columns[0]});
    draw();
  }
  function draw(){
    const label=element('small','aw-hint',auditNumber(state.rows)+' data rows · '+state.columns.length+' columns'+
      (state.visibleOnly?' · '+auditNumber(state.omitted)+(state.omitted===1?' row omitted':' rows omitted'):''));
    const choose=action('Select all',()=>{
      for(const row of state.choices)row.selected=true;
      display();
    },'outline');
    const clear=action('Clear',()=>{for(const row of state.choices)row.selected=false;display()},'outline');
    const tools=group(label,element('div','grow'),choose,clear);
    tools.classList.add('aw-rule-tools');
    const list=element('div','aw-scan aw-suggestions');
    const help=state.total?
      'Review the patterns before selecting them. A match in these rows can be a coincidence.':
      'No common formula or arithmetic pattern found. You can add your own checks below.';
    body.replaceChildren(tools,list,note(help));
    if(state.total>32)body.append(note('Showing the first 32 of '+state.total+' suggestions. Select fewer columns for more.'));
    function display(){
      choose.hidden=state.choices.length>16||!state.choices.length;
      clear.hidden=!state.choices.length;
      const rows=state.choices.map((row,i)=>{
        const text=agentRuleText(row.condition);
        const pick=element('input');pick.type='checkbox';pick.checked=row.selected;
        pick.setAttribute('aria-label','Use '+text);
        pick.onchange=()=>{row.selected=pick.checked;update()};
        const name=element('label','aw-rule-name',text);
        pick.id='aw-rule-'+i;name.htmlFor=pick.id;
        if(row.manual){
          const remove=action('Remove',()=>{
            state.choices.splice(i,1);display();
          },'outline');
          remove.setAttribute('aria-label','Remove '+text);
          return [pick,name,'Added by you',remove];
        }
        return [pick,name,auditNumber(row.matched)+' of '+auditNumber(state.rows),row.first?jump(row.first):'—'];
      });
      list.replaceChildren();
      if(rows.length)list.append(agentResultTable('Available rules',['Use','Rule','Matching rows','First exception'],rows));
      update();
    }
    const editor=element('div','aw-rule-edit');
    const field=selectInput('Check column',state.columns,state.column);
    const type=selectInput('Rule type',Object.entries(agentTableRules));
    const left=selectInput('First column',state.columns),right=selectInput('Second column',state.columns,state.columns[1]);
    const value=textInput('Bound','0'),tolerance=textInput('Tolerance','0');
    const add=run('Add rule',()=>{
      const rule=type.value,{two,compare,bound}=agentRuleKind(rule);
      const condition={field:field.value,rule};
      if(bound)condition.value=agentNumber(value.value);
      if(compare){
        condition.left=left.value;
        if(two)condition.right=right.value;
        agentRequire(condition.left!==field.value&&(!two||condition.right!==field.value),'Choose other columns for this comparison.');
        const margin=agentNumber(tolerance.value||'0');
        agentRequire(margin>=0,'Use a nonnegative tolerance.');
        if(margin)condition.tolerance=margin;
      }
      const old=state.choices.find(row=>JSON.stringify(row.condition)===JSON.stringify(condition));
      if(old?.selected){message.textContent='That rule is already selected.';return}
      agentRequire(chosen().length<16,'Select up to 16 rules.');
      if(old)old.selected=true;
      else{
        agentRequire(state.choices.filter(item=>item.manual).length<16,'Remove a manual rule before adding another.');
        state.choices.push({condition,selected:true,manual:true});
      }
      display();
    },'outline','Plus');
    function edit(){
      const {compare,two,bound}=agentRuleKind(type.value);
      editor.replaceChildren(agentField('Check column',field),agentField('Rule type',type));
      if(bound)editor.append(agentField('Bound',value));
      if(compare){
        editor.append(agentField(two?'First column':'Equals',left));
        if(two)editor.append(agentField('Second column',right));
        editor.append(agentField('Tolerance',tolerance));
      }
      editor.append(add);
    }
    type.onchange=edit;edit();
    const manual=subtitle('Add your own rule');
    body.append(manual,editor);
    bottom('Runs locally. No cells or formulas are changed.',status,back,execute);
    display();
  }
  if(state.source)draw();
  else try{read()}catch(e){message.textContent=e.message}
}
