'use strict';
function changeSavedSummary({earlier,current}){
  if(earlier==='unavailable'&&current===earlier)return 'No saved Excel results available for this cell.';
  if(earlier==='matched'&&current===earlier)return 'Both saved results match the fresh calculations.';
  return 'Saved results · Earlier '+earlier+' · Current '+current;
}
function changeRecipe(address,includeFormula=false,requireSaved=false,includeCalendar=false,includeReplacement=false){
  return {format:'khartoum.recipe/v1',steps:[{tool:'explain_change',args:{address,includeValues:true,...(includeCalendar?{includeCalendar:true}:{}),...(includeReplacement?{includeReplacement:true}:{}),...(includeFormula?{includeFormula:true}:{}),...(requireSaved?{requireSaved:true}:{})}}]};
}
function changeSourceLabel(data,current){
  const item=data.items.find(v=>v.address===data.revisedFormula);
  if((current?item.currentType:item.earlierType)!=='formula')return changeLiteralLabel(item,current);
  const {i,x,y}=agentScope({formulas:true}).point(data.revisedFormula);
  const source=model.getCellContent(i,y+1,x+1);
  agentRequire(source.startsWith('='),changeGraphError);
  return source;
}
function changeBaselineFile(workbook,name){
  return new File([serializeBook(workbook)],name+'.khartoum',{type:'application/json'});
}
function agentChangePanel(ctx){
  const {scope,view,selected,draft,run,mode,note,subtitle,bottom,message,ticket,signal}=ctx;
  const state=draft.changedResult??={address:selected};
  const again=()=>mode('changes');
  const guard=()=>agentRequire(!signal.aborted&&draft.changedResult===state&&sameAgentRevision(ticket),
    'The workbook changed. Start a new comparison.');
  const sample=()=>changeBaselineFile(encoreWorkbook(true),'Encore-Earlier');
  const back=state.fromRange?()=>mode('rangeCompare'):state.fromAsk?()=>mode('questions'):()=>mode('inspect');
  takeEarlierWorkbook(draft,state);
  if(state.data){
    guard();
    changeResults(ctx,state,guard);
    return;
  }
  const box=textInput('Formula cell',state.address);
  box.oninput=()=>{state.address=box.value};
  const permission=checkBox('Allow formula access and show values along visible paths in both workbooks for this run.');
  const revised=checkBox('Include one revised formula. Test arithmetic, criteria, lookups or an array mode change on copies only.',!!state.revised);
  const replacement=checkBox('Test one formula replaced by a typed value or blank, or the reverse. Keep the current entry in proposals.',!!state.replacement);
  const calendar=checkBox('Include date and time results. Show elapsed changes and keep calendar inputs private.',!!state.calendar);
  const strict=checkBox('Require matching saved results in both Excel files, with no tolerance.',!!state.requireSaved);
  const pick=agentBaselinePicker(state,message,()=>{
    permission.el.checked=revised.el.checked=replacement.el.checked=calendar.el.checked=strict.el.checked=false;
    state.nightfall=state.calendar=state.replacement=state.revised=state.requireSaved=false;
    view.querySelector('.ch-nightfall')?.remove();
  });
  const start=run('Explain change',()=>compare(),'primary','ChartColumn');
  function setup(){
    view.append(subtitle('Why did this result change?'),
      note('Pick the same result cell in two versions. Khartoum follows the formulas and recalculates every combination of up to five changed inputs in both files.'));
    const row=group(agentField('Formula cell',box),pick);
    row.classList.add('ch-source');
    view.append(row);
    if(['Encore','Encore-Minimum'].includes(book.name)&&!state.baselineFile){
      view.append(action('Use earlier Encore',()=>{
        state.baselineFile=sample();again();
      },'outline','FileClock'));
    }
    if(book.name==='Nightfall'&&!state.baselineFile){
      view.append(action('Use earlier Nightfall',()=>{
        Object.assign(state,nightfallComparison(state.address,state.intent));again();
      },'outline','FileClock'));
    }
    if(state.nightfall){
      const tip=note('The reel is three hours late. Compare the two bookings, then choose Reach a target to test the pickup deadline.');
      tip.classList.add('ch-nightfall');view.append(tip);
    }
    if(state.fromRange)view.append(note('From '+draft.rangeReview.data.range+' · '+(state.revised?
      'This formula changed. Clear the revised formula option to allow input changes only.':
      'Looking for changes behind this result. If an upstream formula changed, include one revised formula.')));
    if(state.intent)view.append(note('After the comparison, check which earlier inputs could reach '+
      ({at_least:'at least ',at_most:'at most ',equal:'exactly '}[state.intent.relation]||'')+
      (state.intent.goalCell??state.intent.calendarGoal??state.intent.goal??'the earlier result')+'. Each proposed edit needs your review.'));
    view.append(note('Use the same sheet names and cell positions. For moved rows, compare records by ID instead.'),permission.row,revised.row,replacement.row,calendar.row,strict.row);
    bottom('Both files stay on this device. No values are changed.',
      action(state.fromRange?'Back to range':state.fromAsk?'Back to Ask':'Back',back,'outline','ArrowLeft'),start);
    if(state.error){message.textContent=state.error;delete state.error}
  }
  async function compare(tour=false){
    guard();
    const file=state.baselineFile;
    agentRequire(file,'Choose a baseline workbook for this comparison.');
    agentRequire(tour||permission.el.checked,'Allow formula access before comparing versions.');
    agentRequire(!state.intent?.calendarGoal||calendar.el.checked,'Include date and time results to search for this calendar target.');
    const raw=state.address.trim();
    const {address}=scope.point(raw.includes('!')?raw:quoteSheet(current().name)+'!'+raw);
    state.address=address;
    const status=element('p','aw-explain','Reading the earlier version…');
    status.setAttribute('role','status');
    const stop=action('Stop',again,'outline','X');
    view.replaceChildren(subtitle('Explaining '+address),status);
    bottom('Recalculating local copies in Blood.',stop);stop.focus();
    try{
      const task={ticket,signal,guard};
      const reference=await agentBaselineRead(file,task);
      guard();
      const data=await changeWorkerRead({address,includeValues:true,includeFormula:revised.el.checked,includeReplacement:replacement.el.checked,includeCalendar:calendar.el.checked,requireSaved:strict.el.checked},reference,task,phase=>{status.textContent=phase});
      guard();
      // Only this local comparison view shows the two authorized sources.
      // Every agent response, recipe and Excel report omits their text.
      const sources=data.revisedFormula?[withRevision(reference,()=>changeSourceLabel(data,false)),changeSourceLabel(data,true)]:null;
      delete state.goal;
      Object.assign(state,{data,sources,requireSaved:strict.el.checked,tab:state.intent&&data.canRestore?'goal':'inputs',
        autoSearch:!!(state.intent&&data.canRestore),focus:null,exact:false});
    }catch(error){
      if(signal.aborted)return;
      state.error=toolFailure(error).message;
    }
    if(!signal.aborted)again();
  }
  if(draft.encore){
    delete draft.encore;
    state.baselineFile=sample();
    compare(true).catch(error=>{if(!signal.aborted){setup();message.textContent=toolFailure(error).message}});
  }else setup();
}
// The local view can show a nearby bold worksheet heading for context.
// Only the scoped address and typed observations enter a saved comparison.
function changeLabelFor(scope,address){
  const {i,x,y}=scope.point(address),s=book.sheets[i];
  for(const [col,row] of [[x-1,y],[x,y-1]]){
    if(!scope.visible(i,col,row))continue;
    // Avoid copying a neighboring cell whose text is suppressed by a
    // custom format or a conditional rule into the comparison heading.
    try{changeCell(scope,{i,x:col,y:row})}catch{continue}
    const cell=model.getCell(i,row+1,col+1),style=sheetCellStyle(s,col,row);
    if(cell?.type===2&&style.bold&&/\p{L}/u.test(cell.text)&&cell.text.length<=42&&
      !style.hideValue&&!model.getCellContent(i,row+1,col+1).startsWith('='))return cell.text.trim();
  }
  return address;
}
function changeFormatter(scope,address){
  const {i,x,y}=scope.point(address),style=sheetCellStyle(book.sheets[i],x,y);
  return (value,signed=false)=>{
    if(typeof value==='boolean')return value?'TRUE':'FALSE';
    const num=signed?Math.abs(value):value,raw=String(Number(num.toPrecision(10)));
    const formatted=renderedValue(raw,num,style).trim();
    const precise=!formatted||num!==0&&formatted===renderedValue('0',0,style).trim();
    return (signed&&value?(value>0?'+':'−'):'')+(precise?raw:formatted);
  };
}
// Work from the rendered dollar amounts so a cent difference is visible
// with the same rounding rules as the sheet. Ignore other formats.
// This is a display check only. Never adjust any share to balance the bars.
function changeDisplayNote(data,format){
  if(data.resultType)return 'Elapsed changes · Full precision shows days.';
  const generic='The total uses unrounded contributions.';
  const cents=value=>{
    const match=/^\$((?:\d{1,3}(?:,\d{3})+|\d+))\.(\d\d)$/.exec(format(Math.abs(value)));
    if(!match)return null;
    const n=Number(match[1].replaceAll(',','')+match[2]);
    return Number.isSafeInteger(n)&&n<1e14?Math.sign(value)*n:null;
  };
  const total=cents(data.difference),parts=data.items.map(({effect})=>cents(effect));
  if(total==null||parts.includes(null))return generic;
  const diff=Math.abs(total-parts.reduce((a,b)=>a+b,0));
  if(!diff||diff>Math.ceil(data.inputs/2))return generic;
  return 'Rounded contributions differ by '+diff+(diff===1?' cent. ':' cents. ')+generic;
}
function changeResults(ctx,state,guard){
  const {data}=state,{session,scope,view,run,mode,note,jump,bottom,showReview}=ctx;
  const historical=ctx.historical;
  const big=data.resultType?(v,interval)=>changeCalendarLabel(data,v,interval):changeFormatter(scope,data.address);
  const title=historical?'Result change':changeLabelFor(scope,data.address);
  const names=data.items.map(item=>historical?item.address:changeLabelFor(scope,item.address));
  const labels=names.map((name,i)=>names.indexOf(name)!==names.lastIndexOf(name)?data.items[i].address:name);
  const formats=data.items.map(item=>{
    const fmt=changeFormatter(scope,item.address);
    return (value,latest=false)=>value==null?changeLiteralLabel(item,latest):fmt(value);
  });
  const rank=data.items.map((_,j)=>j).sort((a,b)=>Math.abs(data.items[b].effect)-Math.abs(data.items[a].effect));
  const all=data.combinations-1;
  state.focus??=rank[0];
  function review(mask){
    guard();
    const {request,job,expected}=changeRestore(data,mask);
    const preview=session.call('preview_inputs',request);
    agentRequire(preview.outputs[0].after.type==='number'&&preview.outputs[0].after.value===expected,
      'The result changed during preview. Compare the workbooks again.');
    showReview(preview.proposal,job);
  }
  const root=element('div','ch-results');
  const lead=element('div','ch-lead');
  const amount=element('strong','',data.difference?big(data.difference,true):'No net change');
  amount.title=String(data.difference)+(data.resultType?' days':'');
  amount.dataset.sign=Math.sign(data.difference);
  const summary=element('div','ch-heading');
  const pair=element('span',data.resultType?'ch-calendar':'');
  pair.append(element('span','',big(data.earlier)),' → ',element('span','',big(data.current)));
  pair.title=data.earlier+' → '+data.current+(data.resultType?' days':'');
  summary.append(element('h3','',title),group(jump(data.address),pair));
  const reset=action('New comparison',()=>{
    // Keep the route back to the question, but drop the earlier file,
    // grants, results and target before accepting another comparison.
    ctx.draft.changedResult={address:state.address,fromAsk:state.fromAsk};mode('changes');
  },'outline','ListRestart');
  if(data.resultType){
    lead.classList.add('ch-calendar-lead');
    summary.append(element('small','','Excel '+data.dateSystem+' · '+(data.resultType==='time'?'Elapsed hours':'Dates and times')+' · Changes in days and hours'));
  }
  lead.append(summary,amount,historical?historical.back:state.fromRange?action('Back to range',()=>mode('rangeCompare'),'outline','ArrowLeft'):reset);
  const controls=element('div','ch-controls');
  const body=element('div','ch-body');
  const different=Object.values(data.savedResults).includes('different');
  const close=Object.values(data.savedResults).includes('close');
  const saved=changeSavedSummary(data.savedResults);
  const badge=element('span','aw-ready',data.combinations+' of '+data.combinations+' matched in both files');
  const evidence=element('details','ch-evidence');
  evidence.append(element('summary','',data.cells+' cells traced · '+data.calculations+' calculations · How this works'),
    note(historical?historical.caption:'Earlier file · '+state.baselineFile.name+'   /   Current workbook · '+book.name),
    note(saved),
    note('An input’s contribution is its average effect across '+data.orders+' possible order'+(data.orders===1?'':'s')+
      ' of changes. This shares the effect of interactions between the inputs. Restoring a single input keeps all the others at their current values.'),
    note('Each combination produced the same result in both files. This explains the worksheet calculation. It cannot tell you why an input changed.'),
    note('Contributions use the full numbers. The difference left after adding them is '+data.residual+'.'));
  const actions=[
    run('Save recipe',()=>{
      guard();
      download('Explain change.khrecipe.json',JSON.stringify(changeRecipe(data.address,!!data.revisedFormula&&!data.replacement,state.requireSaved,!!data.resultType,!!data.replacement),null,2)+'\n','application/json');
    },'outline','FileDown'),
    run('Excel report',()=>{
      guard();
      download('Change evidence.xlsx',snapshotReportBytes(changeReport(data)),officeMime(false));
    },'outline','Sheet')
  ];
  function footer(extra){
    const hint=historical?'Read-only interval. Excel includes numeric inputs and contributions.':data.replacement?'Proposals keep the current entry in '+data.revisedFormula+'. Excel omits the replacement value.':
      data.revisedFormula?'The earlier formula is for comparison only. Input proposals keep the current formula.':
      data.inputs&&!data.canRestore?'Restore requires numbers or logical inputs in automatic mode. Excel omits text and calendar inputs.':
      'Excel includes the input values. The recipe saves the request only.';
    bottom(hint,...actions,...(extra&&data.canRestore?[extra]:[]));
  }
  const buttons=[];
  function select(tab){
    state.tab=tab;body.replaceChildren();
    for(const [name,button] of buttons)button.setAttribute('aria-pressed',String(tab===name));
    if(!data.inputs){
      body.append(note('No inputs changed on the paths to this formula.'));
      footer();return;
    }
    if(tab==='goal')restorePanel(ctx,state,guard,{body,labels,formats,big,buttons});
    else if(tab==='trials')matrix();
    else bars();
  }
  const views=[['inputs','Contributions'],['trials','All combinations ('+data.combinations+')']];
  if(data.canRestore)views.push(['goal','Reach a target']);
  for(const [name,label] of views){
    const button=action(label,()=>select(name),'');
    controls.append(button);buttons.push([name,button]);
  }
  controls.append(element('div','grow'),badge);
  root.append(lead);
  if(different||close){
    const warning=element('div','ch-warning');
    warning.setAttribute('role','status');
    warning.append(element('strong','',saved),
      element('span','',different?
        'This comparison explains the recalculated totals. A saved value differs. Check for edits or recalculate the original in Excel before relying on it.':
        'The saved and recalculated numbers differ slightly. They agree within the worksheet tolerance, which can exceed a cent on large totals.'));
    root.append(warning);
  }
  if(state.intent&&!data.canRestore)root.append(note('Target search requires changed numeric or logical inputs and automatic calculation. The comparison is still available.'));
  root.append(controls,body,evidence);view.append(root);select(state.tab);
  function bars(){
    const rows=element('div','ch-rows'),details=element('div','ch-detail');
    rows.setAttribute('role','group');rows.setAttribute('aria-label','Contributions to the change');
    const max=Math.abs(data.items[rank[0]].effect)||1;
    const scale=element('div','ch-scale'),precision=checkBox('Full precision');
    precision.el.checked=!!state.exact;
    scale.append(element('span','',changeDisplayNote(data,big)),precision.row);
    const showEffect=n=>!state.exact?big(n,true):(n>0?'+':'')+String(n).replace(/^-/,'−');
    function focus(j){
      state.focus=j;
      for(const [key,row] of [...rows.children].entries())row.setAttribute('aria-pressed',String(rank[key]===j));
      const item=data.items[j],fmt=formats[j],formula=changeDefinition(item);
      const path=element('div','ch-path');
      for(const address of item.path){
        if(path.childNodes.length)path.append(element('span','','→'));
        path.append(jump(address));
      }
      const restore=element('div','ch-restore');
      restore.append(element('span','',formula?(data.replacement==='added'?'With the earlier input':'With the earlier formula'):(historical?'With ':'Restore ')+labels[j]+(historical?' at ':' to ')+fmt(item.earlier)),
        element('b','',big(item.reverted)),element('small','',historical?'Result using the later values for all other inputs':'Result with all other inputs held at current values'));
      const span=item.low===item.high?'In every order this changed the result by '+showEffect(item.effect)+'.':
        'Depending on the order, the effect ranged from '+showEffect(item.low)+' to '+showEffect(item.high)+'.';
      const why=element('div','ch-why');
      why.append(path,element('p','',span+' The average over '+data.orders+' order'+(data.orders===1?' is ':'s is ')+showEffect(item.effect)+'.'));
      if(formula){
        if(data.replacement)why.append(element('p','',data.replacement==='removed'?
          'The formula was removed. Its former inputs still count in the comparison.':'A formula was added here. The comparison includes the inputs it uses.'));
        if(item.earlierMode)why.append(element('p','','Formula mode · '+changeLiteralLabel(item,false)+' → '+changeLiteralLabel(item,true)));
        for(const [k,source] of state.sources.entries()){
          const line=element('div','ch-formula');
          line.append(element('span','',k?(historical?'Later':'Current'):'Earlier'),element('code','',source));why.append(line);
        }
      }
      details.replaceChildren(why,restore);
      footer(formula?null:run('Review restoring '+labels[j],()=>review(all^(1<<j)),'primary','ListChecks'));
    }
    for(const j of rank){
      const item=data.items[j],fmt=formats[j];
      const row=action(labels[j],()=>focus(j),'ch-row','');
      row.title=labels[j]+' · '+item.address+' · '+changeLiteralLabel(item,false)+' → '+changeLiteralLabel(item,true)+' · '+item.effect;
      const label=element('span','ch-name',labels[j]);
      if(changeDefinition(item))label.append(element('small','',item.address+' · Formula'+(data.replacement?' '+data.replacement:'')));
      else if(labels[j]!==item.address)label.append(element('small','',item.address));
      const track=element('span','ch-track'),bar=element('i');
      bar.style.width=(Math.abs(item.effect)/max*49)+'%';
      track.append(bar);track.setAttribute('aria-hidden','true');
      const result=element('b','',showEffect(item.effect));result.title=String(item.effect);
      row.dataset.sign=Math.sign(item.effect);
      row.replaceChildren(label,element('span','ch-pair',fmt(item.earlier)+' → '+fmt(item.current,true)),track,result);
      rows.append(row);
    }
    details.setAttribute('aria-live','polite');
    precision.el.onchange=()=>{
      state.exact=precision.el.checked;
      for(const [key,row] of [...rows.children].entries())row.querySelector('b').textContent=showEffect(data.items[rank[key]].effect);
      focus(state.focus);
    };
    body.append(rows,scale,details);focus(state.focus);
  }
  function matrix(){
    const headers=[...labels,'Result',...(data.canRestore?['Review']:[])];
    const table=agentResultTable('All verified combinations',headers,data.trials.map(({mask,result})=>{
      const row=data.items.map((item,j)=>{
        const latest=!!(mask&(1<<j));
        const val=latest?item.current:item.earlier;
        const node=element('span',latest?'ch-current':'',formats[j](val,latest));
        node.title=val==null?changeLiteralLabel(item,latest):(latest?'Current':'Earlier')+' · '+String(val);
        return node;
      });
      const total=element('b','',big(result));total.title=String(result);row.push(total);
      if(!data.canRestore)return row;
      if(mask===all)row.push('Current');
      else if(!canReviewCombination(data,mask))row.push(data.replacement==='added'?'Earlier input':'Earlier formula');
      else{
        const button=run(!mask?'Restore all':'Review',()=>review(mask),'outline','');
        button.setAttribute('aria-label',!mask?'Review restoring all inputs':'Review combination '+(mask+1));
        row.push(button);
      }
      return row;
    }));
    body.append(table,note((historical?'Highlighted values belong to the later version.':'Highlighted values are current.')+' Each row was recalculated in both versions.'+
      (data.replacement?' The current entry in '+data.revisedFormula+' stays fixed.':data.revisedFormula?' The earlier formula can only be tested on a copy.':data.canRestore?' Review any combination before changing the worksheet.':' Text and calendar inputs are labeled by version.')));
    footer();
  }
}
