'use strict';
function agentAskChoices(scope){
  const choices=[],i=book.index,s=book.sheets[i],anchor=agentAddress(i,a.x,a.y);
  if(scope.tabs().includes(i)){
    const selection=rect(),area=quoteSheet(s.name)+'!'+selectionAddress(selection);
    const range=!activeAreas()&&selection[3]>selection[1]&&selection[2]-selection[0]<64;
    choices.push({title:area,sheet:s.name,source:range?{range:area}:{},i,anchor,area});
  }
  for(const i of scope.tabs())for(const table of book.sheets[i].tables||[]){
    const [l,t,r]=table.range;
    if(!scope.visibleRange(auditId(i,l,t),auditId(i,r,t)))continue;
    const name=book.sheets[i].name,here=i===book.index&&table===tableAt();
    choices.push({i,sheet:name,title:table.name+' · '+name,source:{table:table.name},here,
      anchor:here?anchor:agentAddress(i,l,t),area:quoteSheet(name)+'!'+selectionAddress(table.range)});
  }
  return choices;
}
function agentAskPrompts(context){
  const {i,columns,outputs,inputs,first,xs,subject,source,suggestions}=context;
  const options=[],field=outputs[0],input=inputs[0];
  if(subject){
    const metric=subject.focus||field;
    if(metric&&outputs.includes(metric))options.push('Explain '+analysisQuote(metric));
    if(input&&metric&&metric!==input)options.push('What if '+analysisQuote(input)+' were 5'+(metric===subject.focus||outputs[0]===metric?'':' watch '+analysisQuote(metric))+'?');
    if(input&&field)options.push('How many '+analysisQuote(input)+' to reach '+analysisQuote(field)+' of 120?');
  }
  if(suggestions.length)options.push(suggestions[0]);
  if(!subject&&source.table&&columns.length){
    const key=agentRecordDefaultKey(columns),x=xs[columns.indexOf(key)],y=context.here&&a.y>=first&&a.y<=context.last?a.y:first;
    const raw=transformCell(book,model,i,x,y);
    const v=raw.startsWith('s')?JSON.stringify(raw.slice(1)):transformText(raw);
    if(v&&v!=='""'&&v.length<=65&&/^[sndb]/.test(raw)&&(!raw.startsWith('d')||Number.isInteger(+raw.slice(1)))){
      const match=analysisQuote(key)+' '+v;
      options.push(field?'What is '+analysisQuote(field)+' for '+match+'?':'Find '+match);
    }
  }
  const cell=context.anchor.split('!').at(-1);
  if(i===book.index&&model.getCell(i,a.y+1,a.x+1)?.type===16){
    if(model.getCell(i,a.y+1,a.x+1).text==='#SPILL!')options.push('What is blocking '+cell+'?','Where can '+cell+' spill?');
    options.push('Trace error in '+cell,'Group errors');
  }
  if(i===book.index&&model.getCellContent(i,a.y+1,a.x+1).startsWith('='))options.push('Explain '+cell,'Why did '+cell+' change?','Restore '+cell+' to its earlier value');
  if(!subject&&!source.table&&context.area.includes(':'))options.push('What changed in this range?');
  if(suggestions.length>1)options.push(suggestions[1]);
  if(options.length<3)options.push('Read '+cell,'Find errors','Trace '+cell);
  return [...new Set(options.filter(v=>v.length<=1000))].slice(0,4);
}
function agentAskFocus({tool,args,result}){
  if(!args.keys||result.status==='missing'||result.status==='ambiguous')return null;
  const focus=args.field||args.output||args.watch?.[0]||args.fields?.find(f=>result.cells?.find(c=>c.field===f)?.formula)||
    (args.fields?.length===1?args.fields[0]:null)||args.checks?.[0]?.field;
  return {keys:args.keys,focus};
}
// The example has three ordinary questions. The operator asks each one
// and supplies the check separately from the proposed change.
const agentReceiptGuide=[
  ['What is Gross for Receipt VS-1002?','Find the sale','Ask to see the current gross and its source cell.'],
  ['What if Seats were 5?','Try five seats','Ask to recalculate the same receipt on a copy. The original still has two seats.'],
  ['Check Gross is 120','Set the target','Ask to check the live workbook. Expect it to fail until you apply the preview.'],
  ['','Compare both copies','Choose Review with checks, then Run checks. Only Apply changes the order. Undo restores it.']
];
function agentAskPanel({scope,view,draft,run,mode,note,subtitle,jump,bottom,message,showReview,dialog,signal}){
  const choices=agentAskChoices(scope);
  agentRequire(choices.length,'Choose a visible worksheet before asking a question.');
  const owner=book,baseline=model,revision=storageState.latest,now=model.lastCalculation;
  const state=draft.questions??={index:Math.max(0,choices.findIndex(c=>c.here)),entries:[],formulas:false};
  if(draft.receiptGuide){
    draft.receiptGuide=false;
    state.guide=0;state.text=agentReceiptGuide[0][0];
  }
  const source=selectInput('Question source',choices.map((c,i)=>[i,c.title]),state.index);
  const formulas=checkBox('Allow formula text and formula previews',state.formulas);
  const title=group(subtitle('Ask Khartoum'),element('div','grow'),source);title.classList.add('aq-heading');
  const text=textInput('Ask Khartoum',state.text||'');text.spellcheck=false;text.maxLength=1000;
  text.placeholder='Ask about the selected sheet, table or receipt';
  const bar=element('div','aq-bar'),help=element('div','aq-help'),prompts=element('div','aq-prompts');
  const focus=element('div','aq-focus'),results=element('div','aq-results');
  const feedback=element('div','aq-feedback');feedback.setAttribute('role','status');
  const answer=run('Ask',()=>submit(text.value),'primary','ArrowRight');
  const history=element('div','aq-history');
  let context;
  bar.append(text,answer);
  const container=element('div','aq-work'),walk=element('div','aq-guide');
  const proposed=element('div','aq-suggestion');
  const write=value=>{
    rewrite.clear();text.value=state.text=value;text.focus();message.textContent='';
  };
  const rewrite=agentRephraseControl({text,host:proposed,signal,current,context:()=>context,replace:write});
  container.append(title,help,walk,focus,bar,proposed,prompts,feedback,results,history);
  view.append(container);
  function current(){
    agentRequire(!signal.aborted&&dialog.open&&book===owner&&model===baseline&&storageState.latest===revision&&model.lastCalculation===now,
      'The workbook or permissions changed. Start a new question.');
  }
  function grant(){return {sheets:[context.sheet],formulas:state.formulas}}
  function choose(){
    message.textContent='';
    const selected=choices[state.index];
    let data;
    try{data=agentQuestionData(agentScope({sheets:[selected.sheet]}),selected.source)}
    catch(error){message.textContent=error.message;data=agentQuestionData(scope,{})}
    context={...selected,...data,subject:state.subject};
    display();
  }
  function reset(){
    delete state.guide;rewrite.clear();state.entries=[];state.subject=null;state.verified=false;
    context.subject=null;text.value=state.text='';feedback.replaceChildren();
  }
  source.onchange=()=>{
    reset();state.index=+source.value;state.formulas=formulas.el.checked=false;choose();
  };
  formulas.el.onchange=()=>{
    rewrite.clear();state.formulas=formulas.el.checked;message.textContent='';
    if(!state.formulas&&state.entries.some(e=>e.formulas))reset();
    display();
  };
  text.oninput=()=>{rewrite.clear();message.textContent='';state.text=text.value};
  text.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing){e.preventDefault();answer.click()}};
  function submit(input){
    current();rewrite.clear();
    agentRequire(state.entries.length<16,'Clear this conversation before asking more than 16 questions.');
    const prior=historyQuestion(input,context);
    if(prior){dialog.close();showChanges({range:prior});return}
    const {tool,args}=agentQuestion(input,context);
    if(tool==='compare_range'){
      draft.rangeReview={...args,fromAsk:true};
      mode('rangeCompare');return;
    }
    if(tool==='explain_change'||tool==='preview_restore'){
      // This view has access to one worksheet. A comparison can cross
      // tabs, so request the file and formula permission in its own view.
      draft.changedResult={address:args.address,fromAsk:true,calendar:!!args.includeCalendar,...(tool==='preview_restore'?{intent:args}:{})};
      mode('changes');return;
    }
    if(agentExplanations.includes(tool)||tool==='preview_column'||tool==='trace_issues'||tool==='investigate'||tool==='inspect_spill')agentRequire(state.formulas,
      'Allow formula text and formula previews for this sheet first.');
    const session=agentSession(grant()),result=session.call(tool,args);
    const entry={question:input,tool,args,result,formulas:state.formulas,observation:session.recipes.observations.includes(tool)};
    state.entries.push(entry);
    context.subject=state.subject=agentAskFocus(entry);
    if(state.guide!=null&&state.guide<3&&agentReceiptGuide[state.guide][0]===input&&
      !['ambiguous','missing'].includes(result.status))state.guide++;
    else delete state.guide;
    text.value=state.text=state.guide==null?'':agentReceiptGuide[state.guide][0];state.verified=false;
    display();text.focus({preventScroll:true});
    results.querySelector('.aq-lead')?.scrollIntoView({block:'nearest'});
  }
  function recipe(){
    const steps=state.entries.filter(e=>e.observation)
      .map(({tool,args})=>({tool,args}));
    const reader=agentSession(grant()),format=reader.recipes.format;
    return {format,steps:reader.recipes.validate({format,steps})};
  }
  function verify(){
    current();agentCheckCalc();
    const replay=()=>({steps:state.entries.map(({tool,args,formulas})=>{
      const reader=agentSession({...grant(),formulas});
      return {tool,result:reader.call(tool,args)};
    })});
    const copy=withAgentWorkbook(owner,freshModel(null,now),replay);
    const first={steps:state.entries.map(({tool,result})=>({tool,result}))};
    const check=agentBatch.verify(first,copy);
    agentRequire(check.identical,'Answer '+check.step+' changed on replay. Recheck the source.');
    state.verified=true;display();
  }
  function renderEntry(entry,host){
    const {args}=entry;
    const analyze=()=>{
      current();
      const {input}=analysisInputForAgent(agentScope(grant()),args);
      const {table,range,...option}=args;
      dialog.close();
      openAnalysisChoices([{title:input.title,read:()=>input}],{option,text:analysisPrompt(option)});
    };
    const preview=()=>run('Preview refresh',()=>{
      draft.refreshFrom='questions';draft.refreshTarget=args;mode('refresh');
    },'outline','RefreshCw');
    host.append(element('div','aq-asked',entry.question));
    agentQuestionAnswer({entry,host,jump,note,run,analyze,preview});
    if(entry.tool==='inspect_spill')host.append(run('Inspect spill…',()=>{
      current();const point=agentScope(grant()).point(entry.result.origin);
      jumpAuditCell(point.id);dialog.close();inspectSpill();
    },'outline','Grid2X2'));
  }
  function display(){
    const entries=state.entries,latest=entries.at(-1);
    const hints=agentAskPrompts(context);
    prompts.replaceChildren();focus.replaceChildren();history.replaceChildren();results.replaceChildren();
    walk.replaceChildren();
    prompts.hidden=state.guide!=null;
    if(state.guide!=null){
      const [,title,caption]=agentReceiptGuide[state.guide];
      const leave=action('End walkthrough',()=>{
        if(state.text===agentReceiptGuide[state.guide][0])state.text=text.value='';
        delete state.guide;display();text.focus();
      },'outline','X');
      const label=element('div');
      label.append(element('strong','',String(state.guide+1)+' / 4   ·   '+title),element('span','',caption));
      walk.append(label,leave);
    }else if(!entries.length&&book.name==='Matinee'&&context.source.table==='BoxOffice'){
      walk.append(action('Try the receipt walkthrough',()=>{
        state.guide=0;write(agentReceiptGuide[0][0]);display();
      },'outline','Play'));
    }
    const tag=element('span','aw-hint',context.hidden?context.hidden+' hidden rows · Visible rows only':
      'Local · '+context.sheet+' only');
    help.replaceChildren(tag,element('div','grow'),formulas.row);
    if(rewrite.handle)help.append(rewrite.handle);
    if(context.subject){
      const unpin=action('Clear record',()=>{rewrite.clear();delete state.guide;state.subject=context.subject=null;display();text.focus()},'outline','X');
      focus.append(element('span','',agentRecordLabel({table:context.source.table,keys:context.subject.keys})),unpin);
    }
    for(const hint of hints){
      const chip=action(agentText(hint,63),()=>write(hint),'outline');
      chip.title=hint;prompts.append(chip);
    }
    feedback.textContent=state.verified?'Every field matched on replay · '+entries.length+' answers':'';
    if(latest){
      renderEntry(latest,results);
      for(const entry of entries.slice(0,-1).reverse()){
        const details=element('details','aw-more');
        details.append(element('summary','',entry.question));
        details.ontoggle=()=>{if(details.open&&details.childNodes.length===1)renderEntry(entry,details)};
        history.append(details);
      }
    }else if(state.guide!=null){
      results.append(note('Receipt VS-1002 covers two Circle seats at $24 each. See what five seats would cost and test the result before you approve it.'));
    }else{
      const tip=note(context.columns.length?'Use these headings to ask a question in English or Spanish.':
        'Read a range, trace a formula or find errors. Choose a table above to ask about its columns.');
      const headings=element('div','aq-columns');
      for(const heading of context.columns){
        const insert=action(heading,()=>{
          const before=text.value.slice(0,text.selectionStart),after=text.value.slice(text.selectionEnd);
          const left=before+(!before||/\s$/.test(before)?'':' ')+analysisQuote(heading);
          write(left+after);text.setSelectionRange(left.length,left.length);
        },'');
        headings.append(insert);
      }
      results.append(tip,headings);
    }
    const tools=[],checks=entries.filter(e=>agentCheckStep(e.tool,e.args));
    if(entries.length){
      tools.push(run('Start over',()=>{reset();display();text.focus()},'outline','ListRestart'),
        run('Replay',verify,'outline','Play'));
      if(entries.some(e=>e.observation))tools.push(run('Save recipe',()=>{
        current();download('Khartoum.khrecipe.json',JSON.stringify(recipe(),null,2)+'\n','application/json');
      },'outline','FileDown'));
      const proposal=entries.findLast(e=>e.result.proposal);
      if(proposal&&(latest===proposal||agentCheckStep(latest.tool,latest.args))){
        const eligible=checks.filter(c=>entries.indexOf(c)>entries.indexOf(proposal));
        if(eligible.length){
          const use=run('Review with checks',()=>{
            current();
            const steps=eligible.map(({tool,args})=>({tool,args}));
            showReview(proposal.result.proposal,{format:agentSession(grant()).recipes.format,steps});
          },'primary','ListChecks');
          tools.push(use);
          results.append(note('Review the earlier preview against '+eligible.length+' check step'+(eligible.length===1?'':'s')+
            '. The current workbook is still unchanged.'));
        }else tools.push(run('Review changes',()=>{current();showReview(proposal.result.proposal)},'primary','ListChecks'));
      }
    }else tools.push(action('Back to inspect',()=>mode('inspect'),'outline','ArrowLeft'));
    bottom(!entries.length?'Local questions use visible data. Changes always need review.':
      entries.some(e=>e.observation)?'Recipes include lookup keys and checks. Previews stay separate.':'Preview only. The original is unchanged.',...tools);
  }
  choose();
  requestAnimationFrame(()=>{if(dialog.open&&!signal.aborted)text.focus({preventScroll:true})});
}
