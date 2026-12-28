'use strict';
// A reporting date belongs to the operator. No tool, formula or recipe
// may set the clock in an open workbook. Calculate each trial from the
// same inputs, then discard the copy and keep the counts.
function agentClockReport(rows,details){
  const tab=(...args)=>snapshotReportSheet({prefix:'Clock',
    scope:'Recalculated copies compared with the original saved Excel results. All dates and times are UTC.',
    note:details?'Example addresses included. File names, cell contents and expressions omitted.':
      'File names, cell addresses, contents and expressions omitted.',
    empty:'No differences to list.'},...args);
  const summary=tab('Dates','Reporting dates',
    ['As of UTC','Checked','Live matches','Trial matches','Gained','Lost','Changed','Date order','Language'],
    [226,116,132,142,112,112,116,120,121],
    rows.map(r=>[r.asOf,r.checked,r.priorMatches,r.matched,r.improved,r.regressed,r.changed,r.dateOrder,r.calendar.toUpperCase()]),
    'Gained and Lost compare each trial to the open workbook. Changed includes every recalculated result that differs from the live result.');
  const sheets=[summary];
  if(details)sheets.push(tab('Examples','Saved result comparisons',
    ['As of UTC','Change','Cell','Reason'],[232,211,262,355],rows.flatMap(r=>[
      ...r.gains.map(v=>[r.asOf,'Gained match',v.address,v.kind]),
      ...r.losses.map(v=>[r.asOf,'Lost match',v.address,v.kind]),
      ...r.differences.map(v=>[r.asOf,'Different from saved',v.address,v.kind])
    ]),'Up to twelve addresses per category per date. A lost match also appears among the differences for the trial.'));
  return {name:'Reporting dates',index:0,sheets};
}
function agentClockPanel({ticket,scope,draft,signal,dialog,view,mode,run,note,subtitle,jump,bottom,message}){
  const state=draft.historyDates??={trials:[],text:''};
  const live=agentSavedComparison(scope,model);
  const guard=()=>agentRequire(dialog.open&&sameAgentRevision(ticket)&&!signal.aborted,'The workbook changed. Start a new review.');
  const when=textInput('Calculation time in UTC',state.text);when.spellcheck=false;when.maxLength=24;
  when.placeholder='2021-03-01 or 2021-03-01T16:30:00Z';
  when.oninput=()=>{message.textContent='';state.text=when.value};
  const back=action('Back to workbook check',()=>mode('inspect'),'outline','ArrowLeft');
  const status=element('div','aw-hint');status.setAttribute('role','status');
  const list=element('div','aw-date-history'),detail=element('div','aw-date-evidence');
  const locations=checkBox('Include example addresses in Excel');
  const save=run('Excel report',()=>{
    guard();
    download('Reporting dates.xlsx',snapshotReportBytes(agentClockReport(state.trials,locations.el.checked)),officeMime(false));
  },'outline','Sheet');
  const compare=run('Test date',async()=>{
    guard();
    const clock=agentBatch.clock(when.value.trim());
    agentRequire(clock,'Enter a UTC date or timestamp from 1900 through 9999, such as 2021-03-01.');
    agentRequire(live.checked&&!live.held&&!model.pendingCalculation?.size,'Recalculate the workbook and open a file with visible saved results.');
    agentRequire(state.trials.length<8||state.trials.some(v=>v.asOf===clock.asOf),'Clear the list to try more than eight dates.');
    when.disabled=save.disabled=clear.disabled=true;
    status.textContent='Calculating a private copy as of '+clock.asOf+'…';
    const cancel=action('Stop',()=>mode('asOf'),'outline','X');
    bottom('Stopping leaves the completed dates in this view.',cancel);cancel.focus();
    try{
      const copy=cloneWithSnapshots(ticket.owner);
      const calc=await agentWorkerModel(ticket,copy,signal,guard,null,'Reporting date',null,clock.now);
      guard();
      const report=agentSavedComparison(scope,calc);
      agentRequire(!report.unavailable&&!report.held&&report.checked===live.checked,
        'Changing the date affects visible rows. Remove filters before comparing dates.');
      const result={asOf:clock.asOf,...report};
      const index=state.trials.findIndex(v=>v.asOf===clock.asOf);
      if(index>=0)agentRequire(sameAgentData(state.trials[index],result),'Results changed on replay. Check volatile formulas.');
      else state.trials.push(result);
      state.selected=clock.asOf;
      when.value=state.text=clock.asOf;
    }catch(e){
      if(!signal.aborted)message.textContent=toolFailure(e).message;
    }finally{
      if(!signal.aborted){
        when.disabled=false;paint();when.focus({preventScroll:true});
      }
    }
  },'primary','Play');
  const clear=action('Clear dates',()=>{
    state.trials=[];state.selected=null;locations.el.checked=false;paint();when.focus();
  },'outline','X');
  when.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing){e.preventDefault();compare.click()}};
  const row=group(agentField('Calculation time (UTC)',when),compare);row.classList.add('aw-clock','aw-clock-probe');
  view.append(subtitle('Check a reporting date'),
    note('Test the closing date on an Excel report. TODAY, NOW and text dates with a missing year can change the result. A date alone means midnight.'),
    row,status,list,detail,locations.row);
  function paint(){
    const {trials,selected}=state;
    clear.disabled=save.disabled=!trials.length;locations.row.hidden=!trials.length;
    list.replaceChildren();detail.replaceChildren();
    const summary=auditNumber(live.matched)+' of '+auditNumber(live.checked)+' visible results match the original file';
    const trial=trials.find(v=>v.asOf===selected);
    status.textContent=summary+' at the current calculation time.'+
      (trial?' At '+trial.asOf+', '+auditNumber(trial.matched)+' match.':'');
    if(trials.length){
      const table=agentResultTable('Reporting dates',
        ['As of UTC','Matched','Gained','Lost','Changed'],trials.map(item=>{
          const time=action(item.asOf,()=>{
            state.selected=item.asOf;when.value=state.text=item.asOf;paint();
            list.querySelector('[aria-pressed=true]')?.focus({preventScroll:true});
          },'aw-ref');
          time.setAttribute('aria-pressed',String(item===trial));
          return [time,item.matched+' of '+item.checked,item.improved,item.regressed,item.changed];
        }));
      list.append(table);
      const examples=(label,items,count)=>{
        if(!items.length)return;
        const keys=group(element('span','',label+' · '+count),...items.slice(0,5).map(item=>jump(item.address)));
        if(count>5)keys.append(element('small','aw-hint','First five shown'));
        keys.classList.add('aw-actions');detail.append(keys);
      };
      if(trial){
        examples('New matches',trial.gains,trial.improved);
        examples('Lost matches',trial.losses,trial.regressed);
        examples('Different from saved',trial.differences,trial.checked-trial.matched);
      }
    }
    bottom('A closer match is a clue. It cannot establish when the workbook was saved.',back,...(trials.length?[clear,save]:[]));
  }
  paint();when.focus();
}
