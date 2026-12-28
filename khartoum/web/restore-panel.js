'use strict';
function restoreDescription({search:s,inputs},fmt=String){
  const label={equal:'exactly ',at_least:'at least ',at_most:'at most '}[s.relation];
  const result=s.resultType?v=>changeCalendarLabel(s,v):fmt;
  const target=(s.tolerance?'':label)+(s.goalCell?s.goalCell+' = ':'')+result(s.goal)+(s.tolerance?' ± '+(s.resultType?s.tolerance+' days':fmt(s.tolerance)):'');
  const outcome={met:'The current result already meets the target.',
    unreachable:'No permitted combination meets the target.',
    blocked:'Worksheet checks ruled out every match.',
    proposed:'Proposed result '+result(s.result)+' with '+inputs.length+' edit'+(inputs.length===1?'':'s')+'.'};
  return s.address+' · '+target+' · '+s.qualifying+' of '+s.considered+' combinations meet the target. '+outcome[s.status];
}
function restorePanel(ctx,state,guard,{body,labels,formats,big,buttons}){
  const {run,note,bottom,mode,message,showReview,ticket,signal}=ctx;
  const data=state.data;
  const editable=data.items.map((item,j)=>({item,j})).filter(({item})=>!changeDefinition(item));
  const deadline=state.nightfall&&data.address==='Dispatch!E5'&&data.resultType==='date';
  const options=state.goal??={relation:state.intent?.relation||(deadline?'at_most':'equal'),
    goal:state.intent?.goalCell??state.intent?.calendarGoal??(deadline&&!state.intent?'C5':
      changeCalendarEntry(data,state.intent?.goal??data.earlier)),tolerance:'0',maxEdits:editable.length,
    allow:editable.map(({item})=>item.address)};
  const threshold=selectInput('Target rule',[['equal','Exactly'],['at_least','At least'],['at_most','At most']],options.relation);
  const goal=textInput('Target result',options.goal),tolerance=textInput('Target tolerance',options.tolerance);
  const budget=selectInput('Maximum edits',editable.map((_,i)=>[String(i+1),String(i+1)]),String(options.maxEdits));
  const fields=element('div','ch-fields'),choices=element('div','ch-choices'),answer=element('div','ch-answer');
  answer.setAttribute('role','status');
  const allowed=editable.map(({j,item})=>{
    const address=item.address;
    const c=checkBox(labels[j],options.allow.includes(address));
    c.el.setAttribute('aria-label','Allow restoring '+labels[j]);
    const label=element('span','ch-input-values',formats[j](item.current,true)+' → '+formats[j](item.earlier));
    c.row.title=address;c.row.append(label);choices.append(c.row);
    return {el:c.el,address};
  });
  const controls=[threshold,goal,tolerance,budget,...allowed.map(c=>c.el)];
  const usePrior=action('Use earlier result',()=>{
    goal.value=changeCalendarEntry(data,data.earlier);reset();goal.focus();goal.select();
  },'outline','FileClock');
  const toolbar=group(element('b','','Allow changes to'),element('div','grow'),usePrior);
  if(deadline){
    const useCell=action('Use deadline',()=>{
      threshold.value='at_most';goal.value='C5';reset();goal.focus();goal.select();
    },'outline','Clock');
    controls.push(useCell);toolbar.append(useCell);
  }
  toolbar.classList.add('ch-to');
  fields.append(agentField('Result must be',threshold),agentField('Target',goal),
    agentField(data.resultType?'Tolerance (days)':'Tolerance',tolerance),agentField('Max edits',budget));
  const lookup=run('Find fewest edits',async()=>{
    guard();
    const value=options.goal.trim();
    const target=isA1Address(value)||value.includes('!')?
      {goalCell:value.includes('!')?value:data.address.slice(0,data.address.lastIndexOf('!')+1)+value}:
      data.resultType&&/[-:]/.test(value.slice(1))&&!/e-/i.test(value)?
        {calendarGoal:value}:{goal:agentQuestionNumber(value)};
    const args={address:data.address,relation:options.relation,...target,
      allow:options.allow,maxEdits:options.maxEdits,tolerance:options.relation==='equal'?agentNumber(options.tolerance):0};
    agentRequire(options.allow.length,'Choose at least one input to consider restoring.');
    agentRequire(agentCheck(agentContracts.preview_restore.inputSchema,args),'Check the goal, edit limit and nonnegative tolerance.');
    delete options.result;
    const lock=busy=>{
      for(const el of [usePrior,...controls,...buttons.map(([,button])=>button)])el.disabled=busy;
      tolerance.disabled=busy||threshold.value!=='equal';
    };
    lock(true);
    answer.textContent='Checking the permitted combinations…';
    const cancel=action('Stop',()=>mode('changes'),'outline','X');
    bottom('No changes are applied.',cancel);cancel.focus({preventScroll:true});
    try{
      const test=verifiedRestoreSteps(agentScope({formulas:true}),data,args);
      options.result=await runAgentSteps(test,ticket,signal,guard,phase=>answer.textContent=phase);
      guard();
    }finally{
      if(!signal.aborted){
        lock(false);paint();lookup.focus({preventScroll:true});
        if(options.result)answer.scrollIntoView({block:'nearest'});
      }
    }
  },'primary','Search');
  function paint(){
    answer.replaceChildren();
    const r=options.result;
    if(!r){
      bottom('Khartoum uses earlier values only for checked inputs. All formulas stay current.',lookup);
      return;
    }
    const s=r.search;
    const label={met:'Target met',unreachable:'No match',blocked:'Blocked by checks',proposed:'Proposed result'}[s.status];
    const result=element('div','ch-outcome'),number=element('strong','',s.result==null?label:big(s.result));
    if(s.result!=null){number.title=String(s.result);result.append(element('small','',label))}
    result.append(number);
    const summary=element('div','ch-reason');
    if(s.goalCell)summary.append(element('span','','Fixed goal · '+s.goalCell+' = '+big(s.goal)));
    const count=s.qualifying+' of '+s.considered+' combinations meet the target.';
    const detail=s.status==='met'?'The current value already qualifies.':s.status==='blocked'?
      'The candidates failed worksheet checks. Check validation, precision and new errors.':
      s.status==='unreachable'?'Tested results range from '+big(s.minimum)+' to '+big(s.maximum)+'.':
      'Combination '+s.choice+' · '+r.changed+' visible cells change · No new visible errors.';
    if(r.inputs.length){
      for(const change of r.inputs){
        const j=data.items.findIndex(item=>item.address===change.address);
        summary.append(element('b','',labels[j]+'   '+formats[j](change.from,true)+' → '+formats[j](change.to)));
      }
    }
    summary.append(element('span','',count+' '+detail));
    if(s.skipped)summary.append(element('span','','Worksheet checks ruled out '+s.skipped+' candidate'+(s.skipped===1?'':'s')+'.'));
    answer.append(result,summary);
    const back=action('Edit target',()=>{reset();goal.focus();goal.select()},'outline','Pencil');
    const evidence=run('Excel evidence',()=>{
      guard();
      agentRequire(options.result===r,'Run the search again before exporting.');
      download('Target evidence.xlsx',snapshotReportBytes(restoreReport(data,r,ctx.scope)),officeMime(false));
    },'outline','Sheet');
    const buttons=[back,evidence];
    if(r.proposal)buttons.push(run('Review '+r.inputs.length+' edit'+(r.inputs.length===1?'':'s'),()=>{
      guard();
      agentRequire(options.result===r,'Run the search again before reviewing.');
      showReview(r.proposal,r.checks);
    },'primary','ListChecks'));
    bottom(r.proposal?'Check all '+r.checks.steps[0].args.checks.length+' expected results on a copy before applying.':
      'Edit the target or change which inputs can be restored.',...buttons);
  }
  function reset(){
    message.textContent='';
    tolerance.disabled=threshold.value!=='equal';
    if(tolerance.disabled)tolerance.value='0';
    Object.assign(options,{goal:goal.value,relation:threshold.value,tolerance:tolerance.value,maxEdits:+budget.value,
      allow:allowed.filter(c=>c.el.checked).map(c=>c.address)});
    delete options.result;paint();
  }
  for(const el of controls)el.oninput=reset;
  for(const el of [goal,tolerance])el.onkeydown=e=>{
    if(e.key==='Enter'&&!e.isComposing){e.preventDefault();lookup.click()}
  };
  tolerance.disabled=threshold.value!=='equal';
  if(tolerance.disabled)tolerance.value='0';
  body.append(note(deadline?'The deadline is in C5. A proposal must meet it and keep C5 unchanged.':
    'Enter a value or a cell such as C5. A proposal must keep the goal cell unchanged.'));
  if(data.resultType&&!deadline)body.append(note(data.resultType==='date'?
    'Enter YYYY-MM-DD with optional HH:MM:SS or the Excel '+data.dateSystem+' serial. A date alone means midnight.':
    'Enter elapsed hours as H:MM:SS or the total in days. Values over 24 hours are allowed.'));
  body.prepend(answer);
  body.append(fields,toolbar,choices,note('Only earlier input values are available. Fewer edits come first, then results closer to the target.'+
    (data.revisedFormula?' Every proposal keeps the current '+(data.replacement?'entry':'formula')+' in '+data.revisedFormula+'.':'')));
  paint();
  if(state.autoSearch){
    delete state.autoSearch;
    lookup.click();
  }
}
