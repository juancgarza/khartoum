'use strict';
// Keep one request per workbook. A slow query can be stopped without
// disturbing the worksheet, the undo stack, or the previous results.
let refreshingQueries=false;
function refreshProgress(total){
  $('toast').hidden=true;
  const request=new AbortController();
  const bar=element('div','refresh-status'),msg=element('span');
  msg.setAttribute('role','status');
  const stop=action('Cancel refresh',()=>request.abort(),'outline','X');
  const progress=element('progress');
  progress.setAttribute('aria-label','Query results ready');progress.max=total;
  bar.append(msg,stop,progress);
  function key(e){
    if(e.key!=='Escape'||e.isComposing||document.querySelector('dialog[open]')||
      (e.target!==grid&&!bar.contains(e.target))||!menu.hidden)return;
    e.preventDefault();e.stopPropagation();request.abort();
  }
  function update(target,ready){
    if(ready)progress.value=ready;
    msg.textContent='Refreshing '+(target.queryName||target.name)+' · '+(ready+1)+' of '+total;
  }
  const timer=setTimeout(()=>document.body.append(bar),350);
  document.addEventListener('keydown',key,true);
  return {signal:request.signal,update,finish(){
    clearTimeout(timer);document.removeEventListener('keydown',key,true);
    const focused=bar.contains(document.activeElement);
    bar.remove();if(focused)focusGrid();
  }};
}
function refreshReports(){
  return book.sheets.flatMap(s=>sheetPivots(s).filter(v=>!v.filterOnly).map(view=>({s,view})));
}
// Reports can themselves feed other reports. Build independent layouts
// together, then recalculate before reading their values in the next level.
function updatePivotReports(reports,changed){
  let pending=reports;
  while(pending.length){
    if(changed)compute();
    const waiting=[],ready=[];
    for(const item of pending){
      const {source}=item.view;
      const input=book.sheets.find(s=>s.name===source.sheet);
      if(!input)throw Error('Source sheet missing for '+item.view.name+'.');
      const area=pivotSourceRange(input,source);
      if(item.view.expand&&!source.table)area[3]=Math.max(area[3],usedBounds(input).y);
      const blocked=pending.some(other=>other.s===input&&overlap(other.view.range,area));
      (blocked?waiting:ready).push(item);
    }
    if(!ready.length)throw Error('Circular PivotTable source at '+waiting[0].view.name+'.');
    for(const {s,view} of ready){
      try{
        const layout=buildPivotLayout(pivotOptions(view),view);
        replacePivot(s,layout,view);
        clearBounds(s);
      }catch(e){throw Error(s.name+' · '+view.name+' · '+(e.message||String(e)))}
    }
    pending=waiting;changed=true;
  }
}
function refreshMessage(queries,reports){
  const labels=[];
  if(queries)labels.push(queries+' linked '+(queries===1?'result':'results'));
  if(reports)labels.push(reports+' PivotTable'+(reports===1?'':'s'));
  return 'Refreshed '+labels.join(' and ');
}
async function refreshQueries(sheets=[current()],credentials=null,targets=null,reports=[]){
  if(refreshingQueries){notice('Refresh in progress. Press Esc to cancel.');return}
  const selected=targets||queryTargetList(sheets);
  const status=selected.length?refreshProgress(selected.length):null;
  refreshingQueries=true;
  try{
    if(!selected.length&&!reports.length)throw Error('No linked query results or PivotTables to refresh.');
    const updates=await prepareQueryUpdates(selected,credentials,status);
    if(status?.signal.aborted)throw Error('Refresh canceled.');
    change(()=>{
      for(const [target,result] of updates){
        if(target.queryName)updateQueryTable(target,result);else updateQuerySheet(target,result);
      }
      updatePivotReports(reports,updates.size>0);
    });
    notice(refreshMessage(selected.length,reports.length));
  }catch(e){
    const error=status?.signal.aborted?Error('Refresh canceled.'):e;
    notice(error.message||String(error));throw error;
  }finally{status?.finish();refreshingQueries=false}
}
function refreshLinks(all=false,targets=null,reports=[]){
  const sheets=all?book.sheets:[current()];
  const initial=book,revision=storageState.latest;
  refreshQueries(sheets,null,targets,reports).catch(e=>{
    if(e.code!=='S3Auth')return;
    const session={credentials:null};
    s3Login(session,async()=>{
      try{
        if(initial!==book||revision!==storageState.latest)throw Error('The workbook changed. Refresh again.');
        await refreshQueries(sheets,session.credentials,targets,reports);
      }finally{session.credentials=null}
    });
  });
}
function refreshAllData(){
  refreshLinks(true,null,refreshReports());
}
function refreshSelectedData(){
  const t=tableAt(),s=current(),report=pivotAt();
  if(t?.queryName)return refreshLinks(false,[t]);
  if(s.query&&a.x<s.query.width&&a.y<s.query.height)return refreshLinks(false,[s]);
  if(report&&!report.filterOnly)return refreshPivot(report);
  notice('Select a linked query result or PivotTable to refresh.');
}
