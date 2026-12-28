'use strict';
function issueCount(n,label,many=label+'s'){
  return auditNumber(n)+' '+(n===1?label:many);
}
function issueInputDetail(v){
  const type=v.calendar?v.calendar.resultType+' · Excel '+v.calendar.dateSystem+' · ':'';
  return type+(v.reads?issueCount(v.reads,'direct read')+' · ':'')+issueCount(v.starts,'start');
}
function issueInputNumber(raw,calendar){
  const value=raw.trim();
  if(!calendar)return agentNumber(value);
  if(/^[-+]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(value))return agentNumber(value);
  return changeCalendarGoal(calendar,value);
}
function issueSummary(r){
  const noun=r.basis==='saved'?'difference':'error';
  return issueCount(r.issues,noun)+' in '+issueCount(r.groups,'group')+' · '+issueCount(r.starts,'start')+
    ' · '+auditNumber(r.shared)+' with multiple starts · '+issueCount(r.cycles,'loop');
}
function issueRoute(row){
  const path=row.path.slice();
  if(row.clipped)path.splice(4,0,'…');
  return path;
}
function issueLabel(row){
  return [row.kind,row.error,row.fn,row.external?'Workbook link':'',row.clock?'Clock':'',row.calendar?'Date or time':'',
    row.array?'Array':'',row.loop?'Loop':''].filter(Boolean).join(' · ');
}
// Keep one private index for drill-downs. A scope change, stale workbook,
// canceled run, or exit from this panel drops it. Other tools and approvals
// have to check the worksheet again.
function agentIssuePanel({scope,selected,view,draft,run,mode,note,subtitle,jump,bottom,message,showReview,ticket,dialog,signal}){
  const all=scope.tabs(),saved=importBaselines.has(importChecks.get(book)),state=draft.traceOptions??={};
  const basis=selectInput('Issues to trace',[['errors','Current errors'],...(saved?[['saved','Differences from saved Excel results']]:[])],
    state.basis==='saved'&&saved?'saved':'errors');
  const sheet=selectInput('Trace scope',[['all','All visible sheets'],...all.map(i=>[i,book.sheets[i].name])],state.sheet??'all');
  const settings=element('div','it-settings'),header=element('div','it-title');
  header.append(subtitle('Trace issues'),element('small','aw-tag','LOCAL  /  READ ONLY'));
  settings.append(agentField('Look for',basis),agentField('On',sheet));
  const help=note('Blood groups repeated formulas and follows the cells they read. Select a result to see every starting point that reaches it.');
  const back=action('Inspect',()=>mode('inspect'),'outline','ArrowLeft');
  const start=run('Allow formula access and trace',async()=>{
    state.basis=basis.value;state.sheet=sheet.value;
    const name=sheet.value==='all'?null:book.sheets[+sheet.value].name;
    const grant={formulas:true,tools:['trace_issues'],...(name?{sheets:[name]}:{})};
    reader=agentScope(grant);
    options={basis:basis.value,...(name?{sheet:name}:{})};
    await inspect({includeInputs:true});
  },'primary it-start','ListTree');
  const configure=()=>mode('issues');
  const stop=action('Stop',configure,'outline','X');
  const cache={},stack=[];
  let reader,options;
  if(draft.issueTour){
    help.textContent='Intermission · The cashier confirmed 18 pesos per dollar. Trace 13 errors, follow the four paths to Statement!E5, then test 18 in the shared input.';
  }
  view.append(header,help,settings,note('Only visible results are checked. This view does not open other workbooks, refresh links or share data.'));
  bottom('Permission lasts for this view.',back,start);

  function active(){return view.isConnected&&!signal.aborted}
  function guard(){agentRequire(active(),'Trace closed.')}
  function link(address){
    const button=jump(address);
    button.addEventListener('click',event=>{
      if(!sameAgentRevision(ticket)){
        event.stopImmediatePropagation();message.textContent='The workbook changed. Open a fresh trace.';
      }
    },true);
    return button;
  }
  function path(row){
    const box=element('div','it-path');
    box.setAttribute('aria-label',issueCount(row.hops,'link'));
    for(const [i,addr] of issueRoute(row).entries()){
      if(i)box.append(element('span','it-arrow','→'));
      box.append(addr==='…'?element('span','aw-hint','…'):link(addr));
    }
    if(row.clipped)box.append(element('span','aw-hint',issueCount(row.hops,'link')));
    return box;
  }
  function checks(args,requireClean){
    draft.steps??=[];
    const step={tool:'trace_issues',args:requireClean?{...options,requireClean:true}:{...options,...args}};
    agentRequire(draft.steps.length<16,'A recipe holds up to 16 steps.');
    draft.steps.push(step);
    draft.result=null;mode('recipes');
  }
  async function inspect(args,history){
    requireAgentRevision(ticket,signal,guard);
    const request={...options,...args,limit:8};
    const status=note('Checking visible results…');
    status.setAttribute('role','status');
    view.replaceChildren(header,status);
    bottom('The workbook stays open and unchanged.',stop);
    stop.focus({preventScroll:true});
    try{
      await new Promise(done=>setTimeout(done,0));
      requireAgentRevision(ticket,signal,guard);
      validateToolInput(new Set(['trace_issues']),'trace_issues',request);
      const result=toolReply(await runAgentSteps(issueTraceSteps(reader,request,cache),ticket,signal,guard,phase=>{
        status.textContent=phase+'…';
      }));
      requireAgentRevision(ticket,signal,guard);
      if(history)stack.push(history);
      draw(result,args);
    }catch(error){
      if(!active())return;
      view.replaceChildren(header,note(toolFailure(error).message));
      bottom('No cells changed.',action('Choose another trace',configure,'outline','ArrowLeft'));
    }
  }
  function tryInput(r){
    const box=element('div','it-try'),fields=element('div','it-actions');
    const input=selectInput('Shared input',r.inputs.map(v=>[v.address,v.address+' · '+issueInputDetail(v)]));
    const target=cache.positions.has(auditId())?selected:r.items[0].address;
    const value=textInput('Value to try',''),expected=textInput('Expected result','');
    expected.placeholder='Optional';expected.inputMode='decimal';expected.maxLength=64;
    const meta=()=>r.inputs.find(v=>v.address===input.value).calendar;
    function format(){
      const calendar=meta();
      value.placeholder=calendar?(calendar.resultType==='date'?'YYYY-MM-DD':'H:MM'):'New number';
      value.inputMode=calendar?'text':'decimal';value.maxLength=64;
    }
    input.onchange=()=>{value.value='';format()};format();
    value.oninput=()=>{message.textContent=''};
    const submit=run('Preview input',async()=>{
      requireAgentRevision(ticket,signal,guard);
      const calendar=meta(),proposed=issueInputNumber(value.value,calendar),address=input.value;
      // Stay within the approved scope, including the result to watch.
      const steps=[{tool:'trace_issues',args:{...options,requireClean:true}}];
      if(expected.value.trim())steps.push({tool:'check_cells',args:{checks:[{address:target,expected:agentNumber(expected.value)}]}});
      const grant={formulas:true,tools:['preview_inputs'],...(options.sheet?{sheets:[options.sheet]}:{})};
      const session=agentSession(grant);
      const {proposal}=session.call('preview_inputs',{edits:[{address,value:proposed,...(calendar?{calendar}:{})}],watch:[target]});
      requireAgentRevision(ticket,signal,guard);
      showReview(proposal,{format:session.recipes.format,steps});
    },'outline','Play');
    expected.onkeydown=value.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing){e.preventDefault();submit.click()}};
    fields.append(agentField('Shared input',input),agentField('Value to try',value),agentField('Expected '+target,expected),submit);
    box.append(element('strong','','Test a shared input'),fields,
      element('small','it-note','Enter a known replacement. Review checks for zero errors and, if entered, an exact result.'));
    return box;
  }
  function draw(r,args){
    const overview=r.view==='overview',grouped=r.view==='group';
    const title=element('h3','it-summary',overview?
      issueCount(r.issues,r.basis==='saved'?'difference':'error')+' in '+issueCount(r.groups,'group'):
      grouped?issueCount(r.total,'cell')+' grouped under '+r.start.address:issueCount(r.total,'starting point')+' for '+r.target.address);
    title.tabIndex=-1;title.setAttribute('role','status');
    const line=element('div','it-heading');
    line.append(title);
    if(overview&&(!options.sheet||options.sheet===current().name)&&cache.positions.has(auditId()))
      line.append(run('Trace '+selected,()=>inspect({address:selected},args),'outline','ListTree'));
    const meta=element('div','it-meta');
    const stat=(value,label)=>{const item=element('div');item.append(element('b','',auditNumber(value)),element('span','',label));meta.append(item)};
    stat(r.checked,'Checked');stat(r.starts,'Starts');stat(r.shared,'Multiple starts');stat(r.cycles,'Loops');
    const label=element('small','aw-tag',(r.basis==='errors'?'Current errors':'Saved differences')+'  /  '+(options.sheet||'All visible sheets'));
    view.replaceChildren(label,line);
    if(overview)view.append(meta);
    if(r.partial)view.append(element('p','it-warning','Partial trace. Some cells or ranges could not be inspected.'));
    if(!r.checked)view.append(note('There are no visible results to compare in this scope.'));
    else if(!r.issues)view.append(note(r.basis==='saved'?'Every checked formula agrees with its saved result.':'No visible errors in the checked results.'));
    else{
      const list=element('ol','it-list');
      list.setAttribute('aria-label',overview?'Issue groups':grouped?'Affected cells':'Starting paths');
      list.start=(args.offset||0)+1;
      if(overview)view.append(note('Each cell counts once, under its nearest start. Open a group to see affected cells and their paths.'));
      else if(grouped)view.append(note('Choose All starts to see the other paths to a shared result.'));
      else view.append(note('Each row shows one shortest path from a distinct start. A loop uses its first address as a label.'));
      for(const row of r.items){
        const item=element('li','it-item'),body=element('div','it-body'),head=element('div','it-row');
        if(overview){
          const counts=element('div','it-count');
          counts.append(element('b','',auditNumber(row.count)),element('small','',row.count===1?'cell':'cells'));
          const meter=element('span','it-fill');
          meter.style.width=(100*row.count/r.issues)+'%';counts.append(meter);
          item.append(counts);
          head.append(link(row.address),element('span','it-kind',issueLabel(row)));
          body.append(head,element('small','it-note',issueCount(row.starts,'start')+' · '+auditNumber(row.shared)+' shared'));
        }else{
          head.append(element('span','it-kind',issueLabel(row)));
          if(grouped&&row.shared)head.append(element('small','it-badge','Multiple starts'));
          if(grouped&&!row.hops)head.append(element('small','it-badge','Start'));
          if(row.loop)head.append(element('small','it-note',row.loop));
          body.append(head,path(row));
        }
        if(row.kind==='#SPILL!'||row.error==='#SPILL!'){
          const point=reader.point(row.address);
          if(spillExtent(point.i,point.x,point.y)?.area)head.append(run('Inspect spill…',()=>{
            requireAgentRevision(ticket,signal,guard);
            jumpAuditCell(point.id);dialog.close();inspectSpill();
          },'outline','Grid2X2'));
        }
        const go=overview?run('Open group',()=>inspect({start:row.address},args),'outline','ChevronRight'):
          grouped?run(row.shared?'All starts':'Trace',()=>inspect({address:row.address},args),'outline','ListTree'):
          run('Open group',()=>inspect({start:row.address},args),'outline','ChevronRight');
        go.setAttribute('aria-label',go.textContent.trim()+' · '+row.address);
        item.append(body,go);list.append(item);
      }
      view.append(list);
      if(r.inputs?.length&&r.items.length){
        if(r.basis==='errors')view.append(tryInput(r));
        else{
          view.append(agentResultTable('Shared inputs',['Shared input','Observed reads'],
            r.inputs.map(v=>[link(v.address),issueInputDetail(v)])));
          if(!r.partial)view.append(run('Investigate possible values…',()=>{
            requireAgentRevision(ticket,signal,guard);
            draft.inquiry={sheet:state.sheet,address:cache.positions.has(auditId())?selected:'',budget:8,dates:false};
            mode('investigate');
          },'outline','ListChecks'));
        }
      }
      const page=element('div','it-pages'),offset=args.offset||0;
      if(offset)page.append(run('Previous',()=>inspect({...args,offset:Math.max(0,offset-8)}),'outline','ArrowLeft'));
      if(offset||r.next!=null)page.append(element('small','it-note',auditNumber(offset+1)+'–'+auditNumber(offset+r.items.length)+' of '+auditNumber(r.total)));
      if(r.next!=null)page.append(run('Next',()=>inspect({...args,offset:r.next}),'outline','ArrowRight'));
      if(page.childElementCount)view.append(page);
      const actions=element('div','aw-actions');
      if(r.items.some(item=>item.external)&&workbookSnapshots.has(book))
        actions.append(run('Review saved sources',()=>mode('sources'),'outline','FileClock'));
      if(saved&&r.items.some(item=>item.clock))actions.append(run('Check reporting date',()=>mode('asOf'),'outline','FileClock'));
      if(saved&&r.items.some(item=>item.calendar))actions.append(run('Check date settings',()=>mode('dates'),'outline','FileClock'));
      if(actions.childElementCount)view.append(actions);
      view.append(note(r.note));
    }
    const previous=stack.length?run('Back',()=>inspect(stack.pop()),'outline','ArrowLeft'):
      action('New trace',configure,'outline','ArrowLeft');
    const controls=[previous,run('Add trace to recipe',()=>checks(args,false),'outline','Plus')];
    if(overview&&r.checked)controls.push(run('Add zero-issue check',()=>checks(args,true),'primary','ListChecks'));
    if(!overview&&stack.length>1)controls.splice(1,0,run('All groups',()=>{stack.length=0;return inspect(options.basis==='errors'?{includeInputs:true}:{})},'outline','List'));
    bottom('Select any address to go to the worksheet.',...controls);
    view.scrollTop=0;
    title.focus({preventScroll:true});
  }
}
