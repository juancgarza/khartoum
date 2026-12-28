'use strict';
function agentFilePanel({session,view,draft,run,mode,note,subtitle,bottom,message,signal}){
  const job={format:session.recipes.format,steps:draft.steps};
  agentDraftSteps(session,job);
  const attached=agentNeedsBaseline(job.steps);
  const explains=job.steps.some(s=>agentExplanations.includes(s.tool))||agentComparesFormulas(job.steps);
  const state=draft.files??={selected:[],verify:true};
  const checkCount=job.steps.filter(row=>agentBatch.isCheck(row.tool,row.args)).length;
  const back=action('Back to recipe',()=>mode('recipes'),'outline','ArrowLeft');
  function choose(){
    const picker=element('input');picker.type='file';picker.multiple=true;picker.accept='.xlsx,.khartoum';picker.hidden=true;
    const pick=action('Choose workbooks…',()=>picker.click(),'outline','FileUp');
    const zone=element('div','aw-file-zone');
    zone.append(picker,pick,element('span','aw-hint','Or drop .xlsx and .khartoum files here · 64 MiB each'));
    const list=element('ol','aw-file-list');
    list.setAttribute('aria-label','Selected workbooks');
    const verification=checkBox('Verify by repeating the recipe in a fresh copy of each workbook',state.verify);
    verification.el.onchange=()=>{state.verify=verification.el.checked};
    const when=textInput('Calculation time in UTC',state.asOf||'');
    when.placeholder='Use current time';when.spellcheck=false;when.maxLength=24;
    when.oninput=()=>state.asOf=when.value;
    const clockRow=group(agentField('Calculation time (UTC, optional)',when),element('small','aw-hint',
      'Enter 2021-03-01 for midnight or 2021-03-01T16:30:00Z for a time. Reports include a date you set.'));
    clockRow.classList.add('aw-clock');
    const counter=element('small','aw-hint');counter.setAttribute('role','status');
    const permission=checkBox('Allow formula access for the selected files in this run');
    const start=run('Run on files',async()=>{
      agentRequire(!explains||permission.el.checked,agentComparesFormulas(job.steps)?
        'Allow formula access before comparing formulas.':'Allow formula access before running explanation steps.');
      const selected=when.value.trim(),clock=agentBatch.clock(selected);
      agentRequire(!selected||clock,'Use a real UTC date or timestamp from 1900 through 9999, such as 2021-03-01.');
      const file=draft.baselineFile;
      const reference=attached?await agentBaselineBytes(file):null;
      agentRequire(!explains||permission.el.checked,'Allow formula access before running this recipe.');
      if(!signal.aborted&&draft.baselineFile===file&&when.value.trim()===selected)return execute(explains&&permission.el.checked,reference,clock);
    });
    function refresh(){
      list.replaceChildren();
      for(const [i,file] of state.selected.entries()){
        const row=element('li');
        const remove=action('Remove',()=>{
          state.selected.splice(i,1);refresh();
          (list.children[Math.min(i,list.children.length-1)]?.querySelector('button')||pick).focus();
        },'outline');
        remove.setAttribute('aria-label','Remove file '+(i+1));
        const title=element('span','aw-filename',file.name);
        title.dir='auto';
        const size=agentFileSpec(file)?Math.max(1,Math.ceil(file.size/1024)).toLocaleString('en-US')+' KiB':'Cannot read this file';
        row.append(title,element('small',agentFileSpec(file)?'aw-hint':'aw-error',size),remove);
        list.append(row);
      }
      start.disabled=!state.selected.length;
      list.hidden=!state.selected.length;
      counter.textContent=state.selected.length+' of 128 files';
    }
    function add(files){
      message.textContent='';
      if(state.selected.length+files.length>128){message.textContent='Choose up to 128 files in total.';return}
      state.selected.push(...files);refresh();
    }
    picker.onchange=()=>{add(Array.from(picker.files));picker.value=''};
    zone.ondragover=e=>{e.preventDefault();e.stopPropagation()};
    zone.ondrop=e=>{e.preventDefault();e.stopPropagation();add(Array.from(e.dataTransfer.files))};
    const checks=checkCount?'Each file gets its own reader. A failed check is recorded and the next file still runs.':
      'This recipe only observes data. Add a cell check, saved result check, table rule, reconciliation or formula scan for a pass or fail result.';
    const details=element('details','aw-more');
    details.append(element('summary','',job.steps.length+' recipe steps · '+checkCount+' with checks'));
    const code=element('pre','aw-file-code',JSON.stringify(job.steps,null,2));
    details.append(code);
    view.replaceChildren(group(subtitle('Check files'),element('div','grow'),counter),note(checks),details,zone,list,verification.row);
    if(attached)view.append(agentBaselinePicker(draft,message,()=>{permission.el.checked=false}));
    if(job.steps.some(s=>s.tool==='investigate'))view.append(note(investigationPermission));
    if(explains)view.append(permission.row);
    view.append(clockRow,note('Verification repeats the same file and clock. A repeated result can still fail a rule.'));
    bottom('Reads visible data locally. Leaves the open workbook and all files unchanged.',back,start);
    refresh();pick.focus();
  }
  async function execute(formulas,reference,clock){
    const files=state.selected.slice();
    const title=subtitle('Checking workbooks'),label=element('div','aw-current-file'),bar=element('progress');
    bar.max=files.length;bar.value=0;bar.setAttribute('aria-label','Files checked');
    label.setAttribute('role','status');
    const status=element('small','aw-hint');
    const stop=action('Stop',()=>mode('files'),'outline');
    view.replaceChildren(title,label,bar,status);view.scrollTop=0;
    bottom('Stopping discards the incomplete run. Files stay unchanged.',stop);
    stop.focus();
    try{
      const result=await agentRunFiles(files,job,state.verify,signal,(i,done)=>{
        label.textContent='File '+(i+1)+' of '+files.length+' · '+files[i].name;
        bar.value=i;
        const stats=agentBatch.report(done).totals;
        status.textContent=i+' complete · '+stats.review+' to review · '+stats.errors+' errors';
      },formulas,reference,clock);
      if(!signal.aborted)results(result);
    }catch{
      if(signal.aborted)return;
      choose();message.textContent='The local workbook reader could not start. Check whether your browser permits local workers.';
    }
  }
  function results(report){
    const {totals:t,files}=report;
    const visibility=checkBox('Include file names and addresses in exports');
    const stats=element('div','aw-counts aw-run-counts');
    for(const [value,title] of [[t.passed,'Passed'],[t.review,'To review'],[t.errors,'Errors'],[t.observed,'Observed']]){
      const box=element('div');box.append(element('b','',value),element('span','',title));stats.append(box);
    }
    const passed=t.checked-t.failed;
    const sub=t.checked?auditNumber(passed)+' of '+auditNumber(t.checked)+' checks passed.':'No completed checks.';
    const fresh=state.verify?t.verified+' of '+t.files+' files returned identical results twice.':'Verification was off.';
    const summary=note(sub+' '+fresh+(report.asOf?' Calculated as of '+report.asOf+'.':''));
    summary.setAttribute('role','status');
    const detail=element('div','aw-file-detail'),rows=[];
    const buttons=[];
    function inspect(index,focus=true){
      const file=files[index];
      buttons.forEach((button,j)=>button.setAttribute('aria-pressed',String(j===index)));
      detail.replaceChildren(subtitle(file.index+'   /   '+file.name));
      if(file.status==='error'){
        const problem=note(agentFileProblem(file));problem.classList.add('aw-error');detail.append(problem);
      }else{
        const steps=agentResultTable('Steps for file '+file.index,['Step','Result','Checks','Details'],file.steps.map((s,j)=>{
          const count=s.checked?(s.checked-s.failed)+' of '+s.checked:'—';
          const info=element('div','aw-file-info');
          if(s.tool==='explain_change')info.append(element('span','',s.inputs+' changed inputs · '+s.combinations+
            ' combinations matched · '+s.orders+' orders · '+changeSavedSummary(s.savedResults)));
          if(s.rangeChanges)info.append(element('span','',rangeReviewRules[s.rangeChanges.rule]+' · '+rangeReviewSummary(s.rangeChanges)));
          if(s.versions){
            const reasons=Object.entries(s.versions).filter(([key,n])=>key!=='same'&&n)
              .map(([key,n])=>revisionLabels[key]+' '+n);
            info.append(element('span','',[...reasons,s.moved+' moved',s.cells+' changed cells'].join(' · ')));
          }
          if(s.groups){
            const reasons=Object.entries(s.groups).filter(([key,n])=>key!=='matched'&&n)
              .map(([key,n])=>reconciliationStatuses[key]+' '+n);
            if(reasons.length)info.append(element('span','',reasons.join(' · ')));
          }
          if(s.tool==='check_rounding')info.append(element('span','',
            s.numbers+' amounts · '+s.rounded+' rounded · '+s.suppressed+' suppressed · '+s.invalid+' invalid · '+(s.drift?'Summation precision':roundingVerdicts[s.matches])));
          if(s.record)info.append(element('span','',s.matches===1?'Unique record':s.matches?s.matches+' matching rows':'Missing record'));
          if(s.excel){
            const e=s.excel,v=e.suggestion;
            info.append(element('span','',e.matched+' of '+e.checked+' results matched · '+agentDateTitle(e)));
            if(v)info.append(element('span','','Review '+agentDateTitle(v)+' · '+v.matched+' would match'));
            else if(e.reason)info.append(element('span','',agentDateFinding({dateReview:e})));
            if(e.held||e.unavailable)info.append(element('span','',(e.held+e.unavailable)+' pending or unavailable'));
          }
          if(s.affected!=null)info.append(element('span','',s.affected+' of '+s.rows+' rows affected'+(s.omittedRows!=null?' · '+s.omittedRows+' omitted':'')));
          if(s.examined!=null)info.append(element('span','',s.examined+' cells examined · '+s.skipped+' skipped'));
          if(s.noPattern)info.append(element('span','','No matching formula neighbors.'));
          if(s.issues?.length){
            const addresses=s.issues.map(row=>(row.side==='before'?'Before · ':'')+row.address+(row.rule?' (rule '+row.rule+')':row.kind?' ('+row.kind+')':''));
            info.append(element('code','',addresses.join(' · ')));
          }
          if((!s.record||s.matches===1)&&s.exceptions>s.issues?.length)info.append(element('span','aw-hint','Showing '+s.issues.length+' of '+s.exceptions+' exceptions.'));
          return [(j+1)+'. '+s.tool,label(s.status),count,info.hasChildNodes()?info:'—'];
        }));
        steps.classList.add('aw-run-steps');detail.append(steps);
      }
      if(focus)detail.scrollIntoView({block:'nearest'});
    }
    function label(status){
      return element('span',status==='passed'?'aw-current':status==='observed'?'aw-hint':'aw-error',agentFileStatus[status]);
    }
    for(const [i,file] of files.entries()){
      const name=action(file.name,()=>inspect(i),'aw-ref');name.dir='auto';
      name.setAttribute('aria-label','Inspect file '+file.index+' · '+file.name);
      buttons.push(name);
      const score=file.checks?file.checks.passed+' of '+file.checks.checked:'—';
      rows.push([file.index,name,label(file.status),score,file.verification?'Yes':'—']);
    }
    const selection=agentResultTable('Workbook results',['ID','File','Result','Passed','Verified'],rows);
    selection.classList.add('aw-run-table');
    const again=action('Choose files',()=>{message.textContent='';choose()},'outline','ArrowLeft');
    const excel=run('Excel report',()=>{
      const reportBook=agentBatchWorkbook(report,visibility.el.checked);
      download('Workbook checks.xlsx',snapshotReportBytes(reportBook),officeMime(false));
    },'primary','FileDown');
    const json=run('Save JSON',()=>{
      const data=agentBatchExport(report,visibility.el.checked);
      download('Workbook checks.json',JSON.stringify(data,null,2)+'\n','application/json');
    },'outline','FileDown');
    view.replaceChildren(group(subtitle('Workbook checks'),element('div','grow'),element('span','aw-tag',t.files+' files')),
      stats,summary,selection,detail,visibility.row);
    bottom('Exports omit source values and formulas. Select a file to inspect its steps.',again,json,excel);
    const first=files.findIndex(f=>f.status==='review'||f.status==='error');
    inspect(Math.max(0,first),false);
    view.scrollTop=0;again.focus();
  }
  choose();
}
