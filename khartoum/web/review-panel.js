"use strict";
let reviewTool;
function reviewWindow(focusId){
  if(reviewTool){reviewTool.expand();reviewTool.open(focusId);return}
  const w=reviewTool=sheetTool('Comments and notes','review-window',()=>{reviewTool=null});
  const filter=selectInput('Review status',[['all','All items'],['open','Open'],['resolved','Resolved'],['notes','Notes']],'all');
  const search=textInput('Search comments','', 'search');
  const list=element('div','review-list'),summary=element('small');
  const prev=button('Previous annotation','ChevronLeft',()=>move(-1)),next=button('Next annotation','ChevronRight',()=>move(1));
  const add=action('New comment',()=>commentEditor(),'primary','Plus');
  const identity=button('Change display name','Pencil',setReviewName);
  w.content.append(group(search,filter),list,group(summary,prev,next,flexSpace(),identity,add));
  let entries=[],active,page=0,documentBook=book;
  const perPage=40;
  function collect(){
    const query=search.value.trim().toLowerCase(),mode=filter.value;
    entries=[];
    for(const [i,s] of book.sheets.entries()){
      if(s.hidden)continue;
      for(const [addr,thread] of Object.entries(s.threads||{})){
        if(mode==='notes'||mode==='open'&&thread.resolved||mode==='resolved'&&!thread.resolved)continue;
        if(query&&![s.name,addr,...thread.messages.flatMap(m=>[m.text,m.author.displayName])].some(v=>v.toLowerCase().includes(query)))continue;
        const [x,y]=position(addr);
        entries.push({id:auditId(i,x,y),thread});
      }
      if(mode==='notes'||mode==='all')for(const [addr,note] of Object.entries(s.notes||{})){
        const details=s.noteDetails?.[addr];
        if(query&&![s.name,addr,note,details?.author||''].some(v=>v.toLowerCase().includes(query)))continue;
        const [x,y]=position(addr);
        entries.push({id:auditId(i,x,y),note,details});
      }
    }
    entries.sort((a,b)=>a.id-b.id);
  }
  function move(by){
    if(!entries.length)return;
    const n=entries.findIndex(e=>e.id===active);
    const idx=n<0?(by<0?entries.length-1:0):(n+by+entries.length)%entries.length;
    active=entries[idx].id;page=Math.floor(idx/perPage);
    attempt(()=>jumpAuditCell(active));paint(true);
  }
  function renderMessage(item,m,index,disabled){
    const block=element('div','review-message'),{s,addr}=auditPoint(item.id);
    const top=group(element('b','author',m.author.displayName||'Unknown'),flexSpace());
    if(m.time){
      const time=new Date(/Z$|[+-]\d\d:\d\d$/.test(m.time)?m.time:m.time+'Z');
      const date=element('time','',time.toLocaleString(undefined,{month:'short',day:'numeric',hour:'numeric',minute:'2-digit'}));
      date.title=time.toLocaleString();top.append(date);
    }
    if(!disabled&&!item.thread.resolved){
      top.append(button('Edit comment '+(index+1)+' on '+addr,'Pencil',()=>commentEditor(item.id,m.id)));
      if(index)top.append(button('Remove reply '+index+' on '+addr,'Trash2',()=>removeComment(s,addr,index)));
    }
    block.append(top,reviewMessage(m));return block;
  }
  function card(item){
    const {s,x,y,addr}=auditPoint(item.id),thread=item.thread;
    const row=element('article','annotation');
    row.dataset.cell=item.id;row.classList.toggle('current',item.id===active);
    const go=action(s.name+'!'+addr,()=>{active=item.id;jumpAuditCell(item.id);paint(true)},'annotation-cell','Crosshair');
    go.disabled=!selectableCell(s,x,y);
    const status=thread?thread.resolved?'Resolved':'Open':'Note';
    const disabled=isRestricted(s,'objects');
    const bar=group(go,flexSpace(),element('small','review-state '+status.toLowerCase(),status));
    if(!disabled)bar.append(button(thread?'Delete thread on '+addr:'Delete note on '+addr,'Trash2',()=>{
      if(thread)removeComment(s,addr,0);
      else change(()=>{delete s.notes[addr];if(s.noteDetails)delete s.noteDetails[addr]},true);
    }));
    row.append(bar);
    const actions=group();actions.classList.add('review-options');
    if(thread){
      for(const [n,m] of thread.messages.entries())row.append(renderMessage(item,m,n,disabled));
      if(thread.activity?.length){
        const summary=element('details','review-history');
        summary.append(element('summary','','Activity · '+thread.activity.length));
        for(const entry of thread.activity)summary.append(element('small','',entry.by+(entry.resolved?' resolved':' reopened')+' · '+new Date(entry.time).toLocaleString()));
        row.append(summary);
      }
      if(!disabled){
        if(!thread.resolved)actions.append(action('Reply',()=>commentEditor(item.id),'outline','CornerDownLeft'));
        actions.append(action(thread.resolved?'Reopen':'Resolve',()=>setThreadResolved(s,addr,!thread.resolved)));
        actions.append(action('To note',()=>convertThread(s,addr)));
      }
    }else{
      const author=item.details?.author||'Khartoum';
      const content=element('p','review-text',item.note);
      if(item.details?.runs)paintTextRuns(content,item.note,item.details.runs);
      row.append(element('strong','author',author),content);
      if(!disabled)actions.append(action('Edit note',()=>{jumpAuditCell(item.id);editNote()},'outline'),action('Convert to comment',()=>convertNote(s,addr)));
    }
    if(actions.childElementCount)row.append(actions);
    return row;
  }
  function paint(reveal=false){
    const old=list.scrollTop;
    const n=entries.length,index=entries.findIndex(e=>e.id===active);
    page=Math.min(page,Math.floor(Math.max(0,n-1)/perPage));
    list.replaceChildren();
    if(!n)list.append(element('small','watch-empty','No matching comments or notes. Select a cell to start a conversation.'));
    for(const item of entries.slice(page*perPage,(page+1)*perPage))list.append(card(item));
    prev.disabled=next.disabled=n===0;
    summary.textContent=(index<0?'':(index+1)+' of ')+n+' item'+(n===1?'':'s');
    if(reveal&&index>=0)list.querySelector('.current')?.scrollIntoView({block:'nearest'});
    else list.scrollTop=old;
    w.fit();
  }
  w.open=id=>{
    if(Number.isSafeInteger(id)){active=id;filter.value='all';search.value=''}
    collect();
    const idx=entries.findIndex(e=>e.id===active);
    if(idx>=0)page=Math.floor(idx/perPage);
    paint(true);
  };
  w.refresh=()=>{
    if(book!==documentBook){active=undefined;documentBook=book}
    collect();paint();
  };
  search.oninput=filter.onchange=()=>{page=0;active=undefined;w.refresh()};
  w.open(focusId);
}
function reviewMenu(el){
  const addr=ref(a.x,a.y),s=current(),thread=s.threads?.[addr];
  popup(el,[
    ['Ask Khartoum…',()=>agentWorkbench('questions'),'Search'],
    ['Agent workbench…',()=>agentWorkbench(),'SquareTerminal'],
    ['Tool session…',()=>agentWorkbench('commands'),'SquareTerminal'],
    ['Show comments and notes',()=>reviewWindow(auditId()),'List'],
    ...(!s.notes?.[addr]?[[thread?thread.resolved?'Open resolved thread':'Reply to comment…':'New comment…',()=>commentEditor(),'Plus']]:[]),
    ...(thread?[[thread.resolved?'Reopen thread':'Resolve thread',()=>setThreadResolved(s,addr,!thread.resolved),'Check']]:[
      [s.notes?.[addr]?'Edit note…':'Add note…',editNote,'StickyNote']]),
    ...(s.notes?.[addr]?[['Convert note to comment',()=>{convertNote(s,addr);reviewWindow(auditId())},'ArrowRight']]:[]),
    ['Display name…',setReviewName,'Pencil'],
    ...(!sheetProtected(s)?[['Cell protection…',cellProtectionPanel,'Lock']]:[]),
    ['Workbook statistics…',statisticsPanel,'ChartColumn'],
    ['Check performance…',workbookPerformance,'Activity'],
    ['Check table…',()=>agentWorkbench('tables'),'ListChecks'],
    ['Investigate workbook…',()=>agentWorkbench('investigate'),'Search'],
    ['Trace issues…',()=>agentWorkbench('issues'),'ListTree'],
    ['Show changes…',showChanges,'History'],
    ['Compare a range…',()=>agentWorkbench('rangeCompare'),'ArrowLeftRight'],
    ['Explain a change…',()=>agentWorkbench('changes'),'ChartColumn'],
    ['Compare records…',()=>agentWorkbench('versions'),'ArrowLeftRight'],
    ['Check rounding…',()=>agentWorkbench('rounding'),'ListChecks'],
    ['Reconcile tables…',()=>agentWorkbench('reconcile'),'ArrowRightLeft'],
    ['Check formula patterns…',()=>agentWorkbench('patterns'),'ListChecks'],
    ['Error checking…',errorChecking,'ListChecks']
  ]);
}
