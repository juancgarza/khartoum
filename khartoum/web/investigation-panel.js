'use strict';
function agentInvestigationPanel(ctx){
  const {scope,selected,view,draft,run,mode,note,subtitle,jump,bottom,message,showReview,ticket,dialog,signal}=ctx;
  const state=draft.inquiry??={sheet:'all',address:selected,budget:8,dates:false};
  const guard=()=>agentRequire(draft.inquiry===state&&!signal.aborted&&sameAgentRevision(ticket),
    'The workbook changed. Start a new investigation.');
  const restart=()=>{delete draft.inquiry;mode('investigate')};
  const again=()=>mode('investigate');
  const saved=importBaselines.has(importChecks.get(book));
  const tabs=scope.tabs(),tour=draft.investigationTour&&book.name==='Intermission';
  const heading=title=>{
    const h=element('div','iv-title');
    h.append(subtitle(title),element('small','aw-tag','BLOOD  /  LOCAL'));
    return h;
  };
  function status(text){
    const info=note(text);info.setAttribute('role','status');
    const stop=action('Stop',again,'outline','X');
    view.replaceChildren(heading('Investigate workbook'),info);
    bottom('Working on a copy. You can stop at any time.',stop);
    stop.focus();
    return phase=>{info.textContent=investigationProgress(phase)};
  }
  async function observe(tool,args,tools){
    guard();
    const progress=status('Preparing worksheet evidence…');
    try{
      const result=await workerToolRead(tool,args,{formulas:true,tools,...(state.sheets?{sheets:state.sheets}:{})},
        ticket,signal,guard,progress);
      guard();return result;
    }catch(error){
      if(!signal.aborted){
        view.replaceChildren(heading('Investigation stopped'),note(toolFailure(error).message));
        bottom('No cells changed.',action('Back',again,'outline','ArrowLeft'),action('Start over',restart,'outline','ListRestart'));
      }
    }
  }
  function prepare(){
    const source=selectInput('Investigation scope',[['all','All visible sheets'],...tabs.map(i=>[i,book.sheets[i].name])],state.sheet);
    const budget=selectInput('Step limit',Array.from({length:8},(_,i)=>[String(i+1),String(i+1)]),String(state.budget));
    const focus=textInput('Result to investigate',state.address);
    focus.placeholder='Optional';
    const date=checkBox('Try date settings on copies if a date formula may explain an Excel difference.',state.dates);
    const fields=element('div','iv-fields');
    fields.append(agentField('Scan',source),agentField('Prioritize this cell',focus),agentField('Step limit',budget));
    view.append(heading('Investigate workbook'));
    const intro=element('div','iv-lead');
    intro.append(element('span','iv-label',tour?'INTERMISSION    /    BOX OFFICE':'WORKBOOK REVIEW'),
      element('strong','',tour?'Why did the settlement fail?':'What needs attention?'),
      element('p','',tour?'The cashier has three possible exchange rates and a $4,380 receipt. Find the shared input, then test the rates on copies.':
        'Look for errors, follow a result to its starting formulas and check for external links. A blocked array or a saved Excel difference can lead to another check.'));
    view.append(intro,fields);
    if(saved)view.append(date.row);
    view.append(note('Each step can inspect visible formulas and their references. This review never connects to external files or changes a cell.'));
    const submit=run('Allow formula access and investigate',async()=>{
      const i=source.value==='all'?book.index:+source.value;
      const cell=focus.value.trim();
      const address=cell?scope.point(cell.includes('!')?cell:quoteSheet(book.sheets[i].name)+'!'+cell).address:null;
      const sheet=source.value==='all'?null:book.sheets[i].name;
      if(address&&sheet)agentRequire(scope.point(address).i===i,'Choose a cell on the selected sheet.');
      const args={...(address?{address}:{}),...(sheet?{sheet}:{}),budget:+budget.value,...(saved&&date.el.checked?{testDates:true}:{})};
      Object.assign(state,{sheet:source.value,address:cell,dates:!!args.testDates,budget:args.budget,sheets:sheet?[sheet]:null,args});
      const r=await observe('investigate',args,investigationTools);
      if(!r)return;
      state.report=r;again();
    },'primary','Search');
    source.onchange=()=>{
      if(source.value!=='all'&&+source.value!==book.index)focus.value='';
      else if(!focus.value)focus.value=selected;
    };
    focus.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing){e.preventDefault();submit.click()}};
    bottom('Read only · Up to eight steps',submit);
  }
  function findings(){
    const r=state.report,errors=investigationRead(r,'errors'),array=investigationRead(r,'spill');
    const header=heading('Investigation');
    const lead=element('div','iv-lead');
    const scopeText=r.sheet||issueCount(r.sheets,'visible sheet');
    lead.append(element('span','iv-label',investigationStatus(r)+'    /    '+scopeText),
      element('strong','',investigationHeadline(r)));
    const differences=investigationRead(r,'differences');
    const canTry=scan=>scan?.inputs?.length&&!scan.partial;
    const trial=(basis,label)=>action(label,()=>{
      guard();state.testing=true;state.basis=basis;again();
    },'primary','ListChecks');
    const trace=action('Trace issues…',()=>{
      guard();draft.traceOptions={basis:r.lead==='saved'||r.lead==='saved_input'?'saved':'errors',sheet:state.sheet};mode('issues');
    },'outline','ListTree');
    const newRun=action('Start over',restart,'outline','ListRestart');
    const save=run('Save investigation',()=>{
      guard();
      const job={format:'khartoum.recipe/v1',steps:[{tool:'investigate',args:state.args}]};
      download('Investigate.khrecipe.json',JSON.stringify(job,null,2)+'\n','application/json');
    },'outline','FileDown');
    const actions=element('div','iv-actions');
    const explanation={
      input:issueCount(errors?.issues||0,'error')+' in '+issueCount(errors?.groups||0,'group')+'. A shared input is worth checking against an independent source.',
      saved_input:issueCount(differences?.issues||0,'result')+' differ from the saved file. Check the input against an independent source. Saved results can be stale.',
      links:'Verify the source workbooks before relying on these results. No external data was fetched.',
      spill:array?.note||(array?.state==='capacity'?spillHelp.capacity:
        'Check the blocked area before moving the formula. Existing entries can stay where they are.'),
      dates:'Check how dates were written in the original workbook. The settings have not changed.',
      loop:'Use the starting formulas to inspect the circular reference.',
      errors:'Follow the paths below to see which formulas to check first.',
      saved:'Recalculated results differ from the original Excel file. Saved results can be stale.',
      none:r.status==='complete'?'The listed checks cover visible cells only. They cannot certify the workbook.':'Review the completed steps and the limits below.'
    };
    lead.append(element('p','',explanation[r.lead]));
    if(r.status==='budget')actions.append(action('Allow up to 8 steps',async()=>{
      guard();const args={...state.args,budget:8};
      const next=await observe('investigate',args,investigationTools);
      if(next){state.args=args;state.budget=8;state.report=next;again()}
    },'primary','Play'));
    if(r.lead==='spill'&&array)actions.append(run('Inspect spill…',()=>{
      guard();jumpAuditCell(scope.point(array.origin).id);dialog.close();inspectSpill();
    },'primary','ListTree'));
    if(r.lead==='links')actions.append(run('Review workbook links…',()=>mode('sources'),'primary','ArrowRightLeft'));
    if(r.lead==='dates'||r.lead==='saved'&&saved){
      // A single-sheet suggestion needs a comparison across the whole
      // workbook before it can become a workbook-wide setting.
      const suggestion=r.status==='complete'&&!r.sheet&&investigationRead(r,'dates')?.suggestion;
      if(suggestion)actions.append(run('Review suggestion…',()=>{
        guard();dialog.close();dateOrderPanel(true,suggestion);
      },'primary','FileClock'));
      actions.append(run('Compare date settings…',()=>mode('dates'),suggestion?'outline':'primary','ListChecks'));
    }
    if(canTry(differences))actions.append(trial('saved',canTry(errors)?'Test against saved results…':'Test possible values…'));
    if(canTry(errors))actions.append(trial('errors',canTry(differences)?'Test errors only…':'Test possible values…'));
    if(errors?.issues||investigationRead(r,'differences')?.issues)actions.append(trace);
    if(actions.childElementCount)lead.append(actions);
    view.append(header,lead,investigationEvidence(r,jump));
    if(!r.original&&r.original!==null)view.append(note('Open the original Excel file to compare its saved results.'));
    bottom('Save the question to investigate another copy.',newRun,save);
  }
  function testing(){
    const {report:r,basis}=state,original=basis==='saved';
    const starts=investigationRead(r,original?'differences':'errors').inputs;
    const result=investigationRead(r,original?'saved_path':'error_path')?.address||state.args.address||'';
    const forms=state.forms??={};
    const form=forms[basis]??={input:starts[0].address,values:tour?'17 18 19':'',checks:[{address:result,expected:tour?'4380':''}]};
    const constraint=original?'Clear all errors and match saved Excel results.':'All visible errors must clear.';
    const source=selectInput('Shared input',starts.map(v=>[v.address,v.address]),form.input);
    const values=textInput('Candidate values',form.values);
    const calendar=starts.find(v=>v.address===form.input)?.calendar;
    values.placeholder=calendar?(calendar.resultType==='date'?'2026-04-01 2026-04-02':'8:00 8:30'):'17 18 19';values.maxLength=480;
    const show=element('div','iv-results'),fields=element('div','iv-inputs'),checks=element('div','iv-checkpoints');
    fields.classList.add('iv-trial-controls');
    fields.append(agentField('Shared input',source),agentField(calendar?'Possible values · separate with spaces':'Possible numbers · separate with spaces',values));
    const back=action('Back to findings',()=>{state.testing=false;again()},'outline','ArrowLeft');
    const check=run('Test candidates',async()=>{
      guard();
      const candidates=form.values.trim().split(/\s+/).map(v=>issueInputNumber(v,calendar));
      agentRequire(candidates.length>=2&&candidates.length<=8&&new Set(candidates).size===candidates.length,
        'Enter two to eight different numbers separated by spaces.');
      const args={basis,input:form.input,...(calendar?{calendar}:{}),values:candidates,includeResults:true,checks:form.checks.map(item=>{
        const raw=item.address.trim();
        const point=scope.point(raw.includes('!')?raw:result.slice(0,result.lastIndexOf('!')+1)+raw);
        const goal={address:point.address,expected:agentNumber(item.expected)};
        if(item.tolerance?.trim()){
          goal.tolerance=agentNumber(item.tolerance);
          agentRequire(goal.tolerance>=0,'The absolute tolerance must be zero or greater.');
        }
        return goal;
      })};
      delete form.outcome;
      const next=await observe('preview_recovery',args,recoveryTools);
      if(next){form.outcome=next;again()}
    },'primary','Play');
    const review=run('Review 1 edit',()=>{
      guard();const r=form.outcome;
      agentRequire(r?.proposal,'Test the current candidates first.');showReview(r.proposal,r.checks);
    },'primary','ListChecks');
    function invalidate(){
      guard();delete form.outcome;message.textContent='';show.replaceChildren();bottom(constraint,back,check);
    }
    source.onchange=()=>{
      form.input=source.value;form.values='';invalidate();again();
    };
    values.oninput=()=>{form.values=values.value;invalidate()};
    function rows(){
      checks.replaceChildren();
      for(const [j,c] of form.checks.entries()){
        const address=textInput('Check cell '+(j+1),c.address),expected=textInput('Expected result '+(j+1),c.expected);
        expected.placeholder='Known amount';expected.inputMode='decimal';expected.maxLength=64;
        address.oninput=()=>{c.address=address.value;invalidate()};
        expected.oninput=()=>{c.expected=expected.value;invalidate()};
        const tolerance=textInput('Absolute tolerance '+(j+1),c.tolerance||'');
        tolerance.placeholder='Exact';tolerance.inputMode='decimal';tolerance.maxLength=64;
        tolerance.oninput=()=>{c.tolerance=tolerance.value;invalidate()};
        const row=element('div','iv-inputs iv-goal');
        row.append(agentField('Check cell '+(j+1),address),agentField('Expected result',expected),agentField('Tolerance ±',tolerance));
        if(j)row.append(action('Remove check '+(j+1),()=>{form.checks.splice(j,1);invalidate();rows()},'outline','X'));
        checks.append(row);
      }
      if(form.checks.length<8)checks.append(action('Add expected result',()=>{
        form.checks.push({address:'',expected:''});invalidate();rows();
        checks.querySelectorAll('.iv-inputs')[form.checks.length-1].querySelector('input').focus();
      },'outline','Plus'));
    }
    rows();
    view.append(heading('Test possible values'));
    if(calendar)view.append(note('Excel '+calendar.dateSystem+' · Enter '+(calendar.resultType==='date'?
      'dates as YYYY-MM-DD with an optional T and time, for example 2026-04-01T08:30':
      'times or durations as H:MM, for example 8:30')+'. You can also enter Excel serial days. Use serial days for any date or time checkpoint.'));
    if(original)view.append(note('Include a known result that currently differs from the Excel file. All saved results in scope must agree after the edit, even with a tolerance on your own check.'));
    view.append(note(tour?'The three slips show 17, 18 and 19 pesos per dollar. The receipt says $4,380. Which rate agrees?':
      'Use two to eight possible values and at least one result you know independently. The agent tests one value per copy. It will only propose a unique match.'),fields,checks,show);
    if(form.outcome){
      show.append(recoveryEvidence(form.outcome));
      bottom('Results on copies only.',back,...(form.outcome.proposal?[review]:[]));
      const proof=show.querySelector('[role=status]');
      proof.tabIndex=-1;proof.focus({preventScroll:true});
      show.scrollIntoView({block:'nearest'});
    }else bottom(constraint,back,check);
    for(const host of [fields,checks])host.onkeydown=e=>{
      if(e.target.tagName==='INPUT'&&e.key==='Enter'&&!e.isComposing&&!form.outcome){e.preventDefault();check.click()}
    };
  }
  if(state.testing)testing();
  else if(state.report)findings();
  else prepare();
}
