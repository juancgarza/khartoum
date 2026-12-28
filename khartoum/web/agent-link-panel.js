'use strict';
// The reader and tool clients have no way to authorize this transaction.
// The worksheet recreates every edit from the original in-memory sources.
function reviewAgentLinks(args){
  agentRequire(!refreshingQueries,'Finish the current refresh before reviewing sources.');
  const review=reviewSavedLinks(agentScope({savedLinks:true}),args,true);
  return Object.assign(review,linkAccess(args));
}
function checkLinkRevision(review){
  agentRequire(sameAgentRevision(review),'The workbook changed. Preview saved sources again.');
}
function linkAccess(args){
  return {...agentRevision(),args:{...args}};
}
async function previewAgentLinks(args,signal,guard,progress){
  const access=linkAccess(args);
  guard();
  checkLinkRevision(access);
  const steps=savedLinkSteps(agentScope({savedLinks:true}),args,true);
  const review=await runAgentSteps(steps,access,signal,guard,progress);
  return Object.assign(review,access);
}
function* rebuildLinkSteps(review){
  const plan=yield* savedLinkPlan(agentScope({savedLinks:true}),review.args);
  yield;
  const copy=cloneWithSnapshots(book);
  const edits=yield* stageSavedSources(plan,copy);
  return {plan,copy,edits};
}
async function reconnectAgentLinks(review,consent,signal,guard){
  checkLinkRevision(review);
  guard();
  const prepared=await runAgentSteps(rebuildLinkSteps(review),review,signal,guard);
  agentRequire(prepared.edits.length,'The saved sources or formulas changed. Preview them again.');
  const passes=[];
  const final=await agentWorkerModel(review,prepared.copy,signal,guard,passes);
  agentRequire(!signal.aborted,'Saved source review stopped.');
  guard();
  agentRequire(sameAgentResults(review.test,final),'The recalculation differed from the preview. Preview again.');
  // Keep the actual edit synchronous. Only this call retains the worker
  // replies. Regenerate each request from the edit and check it in full.
  applyReviewedLinks(review,consent,prepared,passes);
}
function runLinkChecks(review){
  return reviewCopyChecks(review,checkLinkRevision,{kind:'links',edits:review.edits.length,...review.report.effects});
}
function linkRisks(report){
  const {effects,comparison}=report;
  return !!(report.refreshErrors||report.unresolved||report.unrecorded!==0||effects?.newErrors||
    comparison?.regressed||comparison?.changedMismatches);
}
function sameSavedInputs(left,right){
  if(left.sources.length!==right.sources.length||!sameAgentData(left.counts,right.counts))return false;
  return left.sources.every(({link,snapshot,meta},i)=>{
    const saved=right.sources[i];
    if(link.id!==saved.link.id||link.name!==saved.link.name||!sameAgentData(meta,saved.meta))return false;
    const a=snapshot?.cells,b=saved.snapshot?.cells;
    if(!a||!b)return a===b;
    if(a.size!==b.size)return false;
    for(const [addr,text] of a)if(b.get(addr)!==text)return false;
    return true;
  });
}
function applyReviewedLinks(review,consent={},prepared=null,passes=null){
  checkLinkRevision(review);
  agentRequire(review.edits.length&&consent.sources===true&&(!linkRisks(review.report)||consent.issues===true),
    'Confirm that you have reviewed the saved inputs and any warnings.');
  const conflict='The saved sources or formulas changed. Preview them again.';
  const gate=review.requirement;
  if(gate)agentRequire(gate.results?.after.checks.ok&&
    agentBatch.verify(gate.results.before,agentBatch.replay(agentGateSession(gate),gate.job)).identical,
    'Run the checks again. All proposed results must pass.');
  const {plan,edits}=prepared||finishWorkbookSteps(rebuildLinkSteps(review));
  agentRequire(sameSavedInputs(plan,review.plan)&&sameAgentData(edits,review.edits),conflict);
  const replay=passes&&((source,now)=>{
    const pass=passes.shift();
    agentRequire(pass&&pass.now===now&&now===review.now&&pass.source===source,conflict);
    return pass.output;
  });
  change(()=>{
    insertSavedSheets(plan);
    agentRequire(plan.sources.every((s,i)=>s.destination===review.plan.sources[i].destination),conflict);
    for(const {i,x,y,original,next} of edits){
      agentRequire(book.sheets[i].rows[y]?.[x]===original,conflict);
      put(book.sheets[i],x,y,next);
    }
  },false,null,()=>{
    agentRequire(!passes?.length,conflict);
    agentRequire(sameAgentResults(review.test,model),'The recalculation differed from the preview. The changes were rolled back.');
    if(gate){
      const after=agentBatch.replay(agentGateSession(gate),gate.job);
      agentRequire(after.checks?.ok&&agentBatch.verify(gate.results.after,after).identical,
        'The checks changed during the update. The changes were rolled back.');
    }
  },review.now,replay);
}
function linkCount(n,word){
  return auditNumber(n)+' '+word+(n===1?'':'s');
}
function linkComparisonText(data){
  return auditNumber(data.before)+' → '+auditNumber(data.after)+' of '+linkCount(data.checked,'visible formula')+
    (data.checked===1?' matches':' match')+' saved Excel results. '+auditNumber(data.improved)+' gained a match. '+auditNumber(data.regressed)+' lost one.';
}
function linkWarningText(data){
  const pieces=[];
  if(data.refreshErrors)pieces.push('Excel reported a refresh error for '+linkCount(data.refreshErrors,'saved source')+'.');
  if(data.unrecorded===null)pieces.push('Some ranges are too large to confirm every input.');
  if(data.unrecorded)pieces.push((data.unrecorded===1?'1 referenced address has':auditNumber(data.unrecorded)+' referenced addresses have')+
    ' no saved entry. A blank or a missing input can cause this.');
  if(data.missingPoints)pieces.push(linkCount(data.missingPoints,'directly referenced cell')+(data.missingPoints===1?' has':' have')+' no saved value.');
  if(data.unresolved)pieces.push(linkCount(data.unresolved,'formula')+' will still have external references.');
  if(data.excluded)pieces.push(linkCount(data.excluded,'protected or generated formula')+(data.excluded===1?' was':' were')+' skipped.');
  if(data.tables)pieces.push('External tables need a local table with matching headings.');
  const changed=data.comparison?.changedMismatches,replaced=data.comparison?.savedErrorsToValues;
  if(changed)pieces.push(linkCount(changed,'changed result')+' would differ from the saved Excel result.');
  if(replaced)pieces.push(linkCount(replaced,'saved error')+(replaced===1?' would become a value.':' would become values.'));
  if(data.effects?.newErrors)pieces.push(linkCount(data.effects.newErrors,'new error')+' would appear.');
  if(!data.linked)return 'No visible links to review.';
  return pieces.join(' ')||'All referenced input addresses have saved entries. Their freshness is unknown.';
}
function linkReviewTable(host,review,{jump,subtitle}){
  const types=[];
  if(review.concerns.length)types.push(['concerns','Conflicting results']);
  if(review.changed.length)types.push(['changed','Changed results']);
  types.push(['edits','Formula edits'],['inputs','Saved inputs']);
  const menu=selectInput('Review details',types,types[0][0]);
  const previous=action('Previous',()=>{page--;render()},'outline','ChevronLeft');
  const next=action('Next',()=>{page++;render()},'outline','ChevronRight');
  const range=element('span','aw-hint');range.setAttribute('role','status');
  const bar=group(subtitle('Inspect'),menu,element('div','grow'),range,previous,next),slot=element('div');
  bar.classList.add('aw-refresh-pages');
  host.append(bar,slot);
  let page=0,inputs;
  menu.onchange=()=>{page=0;render()};
  function render(){
    const kind=menu.value;
    if(kind==='inputs'&&!inputs){
      inputs=[];
      for(const {snapshot,destination} of review.plan.sources)if(snapshot){
        for(const [addr,text] of snapshot.cells)inputs.push({destination,addr,text});
      }
    }
    const source=kind==='inputs'?inputs:review[kind],start=page*8;
    const items=source.slice(start,start+8);
    range.textContent=auditNumber(start+1)+'–'+auditNumber(start+items.length)+' of '+auditNumber(source.length);
    previous.disabled=page===0;next.disabled=start+8>=source.length;
    let headings,rows;
    if(kind==='inputs'){
      headings=['Destination','Cell','Saved input'];
      rows=items.map(item=>[item.destination,item.addr,agentText(item.text,512)]);
    }else if(kind==='edits'){
      headings=['Cell','Current formula','Proposed formula'];
      rows=items.map(e=>[jump(agentAddress(e.i,e.x,e.y)),agentText(e.original,512),agentText(e.next,512)]);
    }else{
      const conflicts=kind==='concerns';
      headings=conflicts?['Cell','Saved in Excel','Now','Proposed']:['Cell','Now','Proposed'];
      const points=items.map(item=>auditPoint(conflicts?item.id:item));
      const proposed=withAgentWorkbook(review.copy,review.test,()=>points.map(p=>agentValue(p)));
      rows=points.map((p,j)=>[jump(agentAddress(p.i,p.x,p.y)),
        ...(conflicts?[agentText(typedExcelText(items[j].type,items[j].saved),512)]:[]),
        agentCellLabel(agentValue(p)),agentCellLabel(proposed[j])]);
    }
    slot.replaceChildren(agentResultTable(menu.selectedOptions[0].textContent,headings,rows));
  }
  render();
}
function agentLinkPanel({session,scope,view,draft,mode,run,note,subtitle,jump,bottom,message,dialog,signal}){
  const tabs=scope.tabs(),select=selectInput('Linked formulas',[['all','All visible sheets'],
    ...tabs.map(i=>[String(i),book.sheets[i].name])],'all');
  const back=action('Back',()=>mode('inspect'),'outline','ArrowLeft');
  const output=element('div','aw-refresh-result aw-source-review');
  const currentArgs=()=>select.value==='all'?{}:{sheet:book.sheets[+select.value].name};
  let busy=false,index;
  function begin(label,footer){
    const controller=new AbortController();
    const cancel=()=>controller.abort();
    signal.addEventListener('abort',cancel,{once:true});
    busy=true;
    select.disabled=preview.disabled=output.inert=true;
    bottom(footer,back,action(label,cancel,'outline','X'));
    function guard(){
      agentRequire(!signal.aborted&&dialog.open&&!controller.signal.aborted,'Saved source review stopped.');
    }
    function finish(){
      signal.removeEventListener('abort',cancel);
      busy=false;
      select.disabled=preview.disabled=output.inert=false;
    }
    return {signal:controller.signal,guard,finish};
  }
  const preview=run('Preview saved inputs',async()=>{
    if(busy||signal.aborted)return;
    const args=currentArgs(),task=begin('Cancel preview','No source files will be opened.');
    const status=note('Preparing a local copy…');
    status.setAttribute('role','status');
    output.replaceChildren(status);
    output.inert=false;
    try{
      const review=await previewAgentLinks(args,task.signal,task.guard,phase=>{status.textContent=phase+' in Blood…'});
      task.guard();
      output.replaceChildren();
      bottom('Previewing leaves the original formulas in place.',back);
      present(review);
    }catch(error){
      if(!signal.aborted&&dialog.open){
        output.replaceChildren();
        bottom('Previewing leaves the original formulas in place.',back);
        if(task.signal.aborted&&index)showIndex(index);
        message.textContent=task.signal.aborted?'Preview stopped. No changes were made.':error.message;
      }
    }finally{task.finish()}
  },'primary','FileClock');
  const header=group(agentField('Linked formulas',select),preview);
  header.classList.add('aw-rule-source','aw-refresh-select');
  view.append(subtitle('Review saved sources'));
  if(draft.marquee)view.append(note('Marquee  /  Two source files are missing. Can the theater confirm its $2,924 share? Preview the saved inputs, inspect the changes, then run the settlement checks.'));
  view.append(note('Try the inputs stored inside this XLSX on a copy. Only values referenced by eligible visible formulas are used. These copies can be incomplete or out of date. No files or URLs are opened.'),header,output);
  async function inventory(){
    if(busy||signal.aborted)return;
    index=null;
    message.textContent='';
    const args=currentArgs(),access=linkAccess(args);
    const task=begin('Cancel scan','Finding visible linked formulas…');
    output.replaceChildren(note('Checking worksheet formulas…'));
    try{
      index=await runAgentSteps(linkInventorySteps(scope,args),access,task.signal,task.guard);
      task.guard();
      checkLinkRevision(access);
    }catch(error){
      if(signal.aborted||!dialog.open)return;
      index=null;
      output.replaceChildren();
      message.textContent=task.signal.aborted?'Scan stopped.':error.message;
      bottom('No changes were made.',back,action('Scan again',inventory,'outline','Search'));
    }finally{task.finish()}
    if(index)showIndex(index);
    else preview.disabled=true;
  }
  function showIndex(result){
    const count=auditNumber(result.total);
    preview.disabled=!result.total;
    const intro=count+(result.total===1?' visible formula refers':' visible formulas refer')+' to '+
      auditNumber(result.files)+(result.files===1?' external workbook. ':' external workbooks. ');
    output.replaceChildren(note(intro+result.note));
    if(result.items.length)output.append(agentResultTable('Linked formulas',['Cell','Source'],result.items.map(row=>[jump(row.address),row.kind])));
    if(result.next)output.append(note('Showing the first '+result.next+' formulas.'));
    bottom('Previewing leaves the original formulas in place.',back);
  }
  select.onchange=inventory;
  inventory();
  function present(review){
    const {report:r,plan}=review;
    if(r.effects){
      const counts=element('div','aw-counts');
      for(const [label,n] of [['Saved inputs',r.values],['Formula edits',r.rewritten],['Downstream changes',r.effects.downstream],['New errors',r.effects.newErrors]]){
        const part=element('div');
        part.append(element('span','',label),element('b',label==='New errors'&&n?'aw-error':'',auditNumber(n)));
        counts.append(part);
      }
      counts.setAttribute('role','status');
      output.append(counts,note(linkCount(r.effects.changed,'visible result')+' would change. '+linkCount(r.effects.clearedErrors,'current error')+' would clear.'));
      output.append(note(r.comparison?linkComparisonText(r.comparison):'There are no saved formula results to verify this preview against.'));
    }
    const warnings=note(linkWarningText(r));
    if(linkRisks(r))warnings.classList.add('aw-error');
    output.append(warnings);
    if(plan.sources.length)output.append(agentResultTable('Saved sources',['External reference','Destination','Inputs','Coverage'],
      plan.sources.map(({link,destination,meta})=>[agentText(link.id+' '+link.name,80),destination||'Unavailable',auditNumber(meta.values),
        !destination?link.type==='table'?'Table':'No usable copy':meta.refreshError?'Refresh error':
          meta.unrecorded===null?'Unverified':meta.unrecorded?auditNumber(meta.unrecorded)+' unrecorded':'All addressed cells'])));
    if(!r.rewritten){
      output.append(note('No eligible saved source can be used. Choose a local source in Data → Workbook links.'));
      return;
    }
    linkReviewTable(output,review,{jump,subtitle});
    const conditions=element('div','aw-plan-checks');
    const accept=checkBox('Copy these saved inputs to visible sheets. They may be stale. Missing entries will be blank.');
    const risk=linkRisks(r)?checkBox('I reviewed the warnings and accept the remaining risks.'):null;
    const consent=element('div','aw-source-consent');
    consent.append(accept.row);
    if(risk)consent.append(risk.row);
    output.append(conditions,consent);
    const label='Reconnect '+auditNumber(r.rewritten)+(r.rewritten===1?' formula':' formulas');
    const apply=action(label,async()=>{
      if(busy||signal.aborted||apply.disabled)return;
      const consent={sources:accept.el.checked,issues:risk?.el.checked};
      const task=begin('Cancel recalculation','Rechecking the proposed results in Blood…');
      message.textContent='';
      apply.disabled=true;
      try{
        await reconnectAgentLinks(review,consent,task.signal,()=>{
          task.guard();
          agentRequire(accept.el.checked===consent.sources&&risk?.el.checked===consent.issues,
            'The confirmations changed. Preview saved sources again.');
        });
        dialog.close();notice('Reconnected '+auditNumber(r.rewritten)+(r.rewritten===1?' formula':' formulas')+' to static copies. Undo to restore the previous links.');
      }catch(error){
        if(!signal.aborted&&dialog.open){
          accept.el.checked=false;
          if(risk)risk.el.checked=false;
          if(task.signal.aborted){
            bottom('One undo restores the original formulas and removes the new sheets.',back,apply);
            message.textContent='Recalculation stopped. No changes were made.';
          }else{
            output.replaceChildren();
            bottom('Preview again before reconnecting.',back);
            message.textContent=error.message;
          }
        }
      }finally{task.finish()}
    },'primary','Check');
    apply.addEventListener('click',e=>{if(!e.isTrusted)e.stopImmediatePropagation()},true);
    function update(){
      apply.disabled=!accept.el.checked||!!(risk&&!risk.el.checked)||!!(review.requirement&&!review.requirement.results?.after.checks.ok);
    }
    accept.el.onchange=update;
    if(risk)risk.el.onchange=update;
    // Fixed promises from the sample's signed statement. Never select
    // acceptance criteria supplied by an imported workbook or a proposal.
    if(draft.marquee){
      const checks=[['A5',3440],['C5',516],['E5',2924],['G5','MATCH'],['D15',0.15]]
        .map(([cell,expected])=>({address:'Settlement!'+cell,expected}));
      const job={format:session.recipes.format,steps:[{tool:'check_links'},{tool:'check_cells',args:{checks}},
        {tool:'check_excel',args:{requireMatch:true}}]};
      review.requirement={job:{...job,steps:session.recipes.assertions(job)}};
    }
    agentPlanPanel({review,session,draft,host:conditions,update,message,evaluate:runLinkChecks});
    update();
    bottom('One undo restores the original formulas and removes the new sheets.',back,apply);
  }
}
