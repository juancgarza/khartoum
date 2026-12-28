'use strict';
// Make the comparison at the same instant, with the same filters, iteration
// seeds and calculation options. Never compare a stale manual value to a
// freshly calculated value, or put the preview into the editor's undo stack.
async function precisionChanges(before,after,check){
  const scope=agentScope(),samples=[[],[],[]];
  let literals=0,results=0,errors=0,cleared=0,n=0,until=performance.now()+24;
  const label=v=>v?.type?agentText(v.text,48):'Blank';
  const compact=v=>v?.type===1?String(Number(Number(v.text).toPrecision(15))):label(v);
  function compare(i,key,a,b){
    if(a?.type===b?.type&&a?.text===b?.text)return;
    const x=key%maxCols,y=Math.floor(key/maxCols);
    if(!scope.visible(i,x,y,before)||!scope.visible(i,x,y,after))return;
    if(!withAgentWorkbook(book,before,()=>changeValueVisible(i,x,y,a))||
       !withAgentWorkbook(book,after,()=>changeValueVisible(i,x,y,b)))return;
    const raw=after.getCellContent(i,y+1,x+1),literal=raw&&!raw.startsWith('=');
    if(literal)literals++;else results++;
    const error=b?.type===16&&a?.type!==16;
    if(error)errors++;
    if(a?.type===16&&b?.type!==16)cleared++;
    const list=samples[error?0:literal?2:1];
    if(list.length<8){
      const left=compact(a),right=compact(b);
      const pair=left===right?[label(a),label(b)]:[left,right];
      list.push([agentAddress(i,x,y),...pair,label(a),label(b)]);
    }
  }
  for(const i of scope.tabs()){
    const a=before.results[i].cells,b=after.results[i].cells;
    for(const map of [a,b])for(const [key,value] of map){
      if(map===a)compare(i,key,value,b.get(key));
      else if(!a.has(key))compare(i,key,null,value);
      if(++n%256===0&&performance.now()>until){
        await new Promise(done=>setTimeout(done,0));
        check();until=performance.now()+24;
      }
    }
  }
  check();
  const first=samples[0].concat(samples[1]),entries=samples[2];
  const rows=[...first.slice(0,5),...entries.slice(0,3),...first.slice(5),...entries.slice(3)].slice(0,8);
  return {literals,results,errors,cleared,rows};
}
function renderPrecisionChange(target,enable,{literals,results,errors,cleared,rows}){
  const count=(n,title)=>n.toLocaleString('en-US')+' '+title+(n===1?'':'s');
  const summary=element('strong','',rows.length?
    count(literals,'input')+' and '+count(results,'result')+' change':'No visible values change');
  target.replaceChildren(summary);
  if(errors||cleared)target.append(element('p',errors?'problem':'',count(errors,'new error')+' · '+cleared+' cleared'));
  if(!rows.length)return;
  const table=element('table'),head=element('tr'),cols=['Full precision','As displayed'];
  if(!enable)cols.reverse();
  for(const title of ['Cell',...cols])head.append(element('th','',title));
  table.setAttribute('aria-label','Precision comparison');
  table.createTHead().append(head);
  const body=table.createTBody();
  for(const [address,a,b,rawA,rawB] of rows){
    const row=element('tr'),left=element('td','',a),right=element('td','',b);
    left.title=rawA;right.title=rawB;
    row.append(element('th','',address),left,right);
    body.append(row);
  }
  const all=literals+results;
  target.append(table,element('small','',(rows.length<all?rows.length+' of '+all.toLocaleString('en-US')+' visible changes. ':'')+
    'Recalculated values before formatting. Only cells visible in both runs are compared.'));
}
function precisionControl(panel,input,prior,settings,reset){
  const {dialog,ok,message}=panel,section=element('div','precision-option'),details=element('div','precision-details');
  const summary=element('div','precision-summary'),note=element('p'),previous=prior.precisionAsDisplayed===true;
  const stale='The workbook or calculation settings changed. Preview again.';
  let job=null,saved=null;
  function stop(){
    job?.abort();job=null;ok.disabled=false;
    cancel.hidden=true;compare.hidden=input.el.checked===previous;
  }
  function refresh(){
    stop();saved=null;summary.replaceChildren();message.textContent='';
    details.hidden=!previous&&!input.el.checked;
    note.textContent=input.el.checked?
      'Round each number to its cell format before using it in other formulas. Excel export drops the extra digits. Save a Khartoum backup to keep them.':
      'Return to the stored numbers. Digits lost in a previous Excel file cannot be recovered.';
  }
  async function preview(){
    const current=new AbortController(),access=agentRevision(),passes=[];
    const guard=()=>agentRequire(dialog.open&&job===current,stale);
    job=current;saved=null;message.textContent='';summary.textContent='Recalculating both ways…';
    compare.hidden=true;cancel.hidden=false;ok.disabled=true;
    try{
      const options=settings(),enabled=input.el.checked;
      const copy={...book,calculation:{...options,precisionAsDisplayed:previous}};
      if(reset.checked||!options.iterate)copy.sheets=book.sheets.map(s=>({...s,iterationSeeds:undefined}));
      const run=(data,tape)=>agentWorkerModel(access,data,current.signal,guard,tape,'Precision preview');
      const before=await run(copy,null),after=await run({...copy,calculation:options},passes);
      const diff=await precisionChanges(before,after,()=>requireAgentRevision(access,current.signal,guard));
      guard();
      renderPrecisionChange(summary,enabled,diff);
      saved={access,passes};
    }catch(e){
      if(job===current){summary.replaceChildren();message.textContent=e.message}
    }finally{if(job===current)stop()}
  }
  function review(){
    if(!saved)return null;
    agentRequire(sameAgentRevision(saved.access),stale);
    const {access,passes}=saved;
    let step=0;
    return {now:access.now,replay(source,now){
      const record=passes[step++];
      agentRequire(record&&record.source===source&&record.now===now,stale);
      return record.output;
    }};
  }
  const compare=action('Preview changes',preview,'outline');
  const cancel=action('Stop preview',()=>{stop();summary.textContent='Preview stopped.'},'outline');
  summary.setAttribute('role','status');
  details.append(note,compare,cancel,summary);
  section.append(input.row,details);
  dialog.addEventListener('close',stop,{once:true});
  panel.form.addEventListener('input',refresh);
  refresh();
  return {section,review,previewChange(){
    input.el.checked=!previous;refresh();preview();
  }};
}
