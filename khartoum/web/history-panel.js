'use strict';
// A local-only review of the selected workbook's automatic and named copies.
// A worksheet agent can be opened with one operator-selected baseline. The
// history view itself never registers a command or grants access to a file.
function historyAction(ui,label,fn,style='outline',icon=''){
  return action(label,async button=>{
    if(button.disabled)return;
    ui.message.textContent='';button.disabled=true;
    try{await fn()}catch(error){
      if(ui.dialog.open)ui.message.textContent=error.message||'Could not check these versions.';
    }finally{button.disabled=false}
  },style,icon);
}
function showChanges(options){
  const sample=options?.example===true;
  const ui=panel('Show changes',null),ticket=agentRevision(),id=book._id;
  const {dialog,content,footer,form,message}=ui;
  const selection=options?.range||quoteSheet(current().name)+'!'+selectionAddress();
  const state={range:selection,named:false,reveal:false,count:10,start:0};
  dialog.classList.add('kh-history');
  let controller,available;
  function guard(){
    agentRequire(dialog.open&&id===book._id&&sameAgentRevision(ticket),'The workbook changed. Open Show changes again.');
  }
  function reset(){
    controller?.abort();
    controller=new AbortController();
    content.replaceChildren();footer.replaceChildren();message.textContent='';
    content.scrollTop=0;
    return {guard,ticket,signal:controller.signal};
  }
  dialog.addEventListener('close',()=>controller?.abort());
  const status=element('p','','Reading versions on this device…');
  const save=action('Save a version…',()=>{dialog.close();versionPrompt()},'primary','FileClock');
  const versions=action('Version history…',()=>{dialog.close();localLibrary(true)},'outline','History');
  content.append(status);ui.open();
  if(sample){
    available=encoreVersions(id);
    scan([null,...available]);
    return;
  }
  savedVersionIndex(id).then(items=>{
    guard();available=items;setup();
  }).catch(error=>{
    if(!dialog.open)return;
    status.textContent='Could not open local history.';
    message.textContent=error.message||'Check storage access in this browser.';
  });
  function setup(){
    reset();dialog.classList.remove('kh-history-results');
    const intro=element('h3','',sample?'Encore · Example versions':book.name);
    const tryExample=book.name==='Encore-Earlier'&&!sample?
      action('Try Encore history',()=>{dialog.close();showChanges({example:true,range:state.range})},'outline','History'):null;
    if(!available.length){
      content.append(intro,element('p','','There are no saved versions here yet. Save a starting point, edit the workbook and return to see which inputs, formulas and results changed.'));
      if(tryExample)footer.append(tryExample);
      footer.append(save);save.focus();return;
    }
    const range=textInput('History range',state.range);
    range.spellcheck=false;
    const named=checkBox('Named versions only',state.named);
    const reveal=checkBox('Show text and formula excerpts in this window',state.reveal);
    const start=selectInput('Start from',[]);
    const count=selectInput('Earlier versions',[1,2,3,5,10].map(n=>[n,'Up to '+n]),state.count);
    const choices=element('div','hs-options');
    const summary=element('p','hs-notice');
    const list=element('div','hs-preview');
    const active=()=>named.el.checked?available.filter(v=>!v.automatic):available;
    const earlier=()=>[null,...active()].slice(+start.value,+start.value+1+Number(count.value));
    function update(){
      const chosen=earlier(),n=chosen.length-1;
      const latest=chosen[0],first=chosen.at(-1);
      load.disabled=n<1;
      summary.textContent=n<1?'No named versions. Include automatic versions or save a named version.':
        'Compare '+n+' earlier version'+(n===1?'':'s')+' with the next copy, by sheet name and position.';
      const stamp=(item,title)=>{
        const box=element('div');
        box.append(element('small','',title),element('b','',historyName(item)),element('small','',historyTime(item)));
        return box;
      };
      list.hidden=n<1;
      list.replaceChildren(stamp(first,'Earliest'),iconSpan('ArrowRight'),stamp(latest,'Latest'));
    }
    function fill(){
      start.replaceChildren(new Option('Open workbook','0'));
      const versions=active();
      versions.slice(0,-1).forEach((item,j)=>start.add(new Option(item.label+' · '+historyTime(item),String(j+1))));
      start.value=String(Math.min(state.start,start.options.length-1));
      update();
    }
    const load=historyAction(ui,'Compare versions',async()=>{
      guard();
      const text=range.value.trim();
      const proposed=text.includes('!')?text:quoteSheet(current().name)+'!'+text;
      const {i,range:area}=agentScope().area(proposed);
      const [l,t,r,d]=area;
      agentRequire((r-l+1)*(d-t+1)<=4096,'Choose a single range of 1 to 4,096 cells.');
      Object.assign(state,{range:quoteSheet(book.sheets[i].name)+'!'+selectionAddress(area),
        start:+start.value,named:named.el.checked,count:+count.value,reveal:reveal.el.checked});
      await scan(earlier());
    },'primary','History');
    choices.append(agentField('Cell or range',range),agentField('Start from',start),agentField('Earlier versions',count));
    content.append(intro,choices,...(sample?[]:[named.row]),list,summary,reveal.row,
      element('p','','Blood recalculates up to 4,096 visible cells per version at the same time. Results can depend on other sheets. Local snapshots do not record authors or every individual edit.'));
    if(!sample)footer.append(versions);
    if(tryExample)footer.append(tryExample);
    footer.append(element('div','grow'),load);
    start.onchange=update;count.onchange=update;
    named.el.onchange=()=>{state.start=0;fill()};
    form.onsubmit=e=>{e.preventDefault();if(load.isConnected)load.click()};
    fill();range.focus();range.select();
  }
  async function scan(entries){
    const task=reset(),progress=element('p','hs-notice');
    progress.setAttribute('role','status');
    const stop=action('Stop',setup,'outline','X');
    content.append(element('h3','',state.range),progress);
    footer.append(stop);stop.focus();
    try{
      const result=await inspectHistory(entries,state.range,state.reveal,task,(i,n,item)=>{
        progress.textContent='Reading '+i+' of '+n+' · '+historyName(item);
      });
      if(task.signal.aborted)return;
      guard();
      const current=reset();
      dialog.classList.add('kh-history-results');
      historyResults(ui,result,current,setup);
    }catch(error){
      if(task.signal.aborted)return;
      setup();message.textContent=error.message||'Could not compare versions.';
    }
  }
}

function historyPlot(series,select){
  const points=series.slice().reverse(),values=points.map(item=>item.value).filter(Number.isFinite);
  if(values.length<2)return null;
  const root=element('div','hs-plot');
  const low=Math.min(...values),high=Math.max(...values);
  const svg=(tag,attrs)=>{
    const node=document.createElementNS('http://www.w3.org/2000/svg',tag);
    for(const [key,value] of Object.entries(attrs))node.setAttribute(key,String(value));
    return node;
  };
  const graph=svg('svg',{viewBox:'0 0 552 66',preserveAspectRatio:'none','aria-hidden':true});
  const description=element('div','hs-axis');
  const shown=v=>v==null?'—':String(v);
  description.append(element('span','','Earliest  '+shown(points[0].value)),
    element('span','','Latest  '+shown(points.at(-1).value)));
  root.append(graph,description);
  const path=svg('path',{class:'hs-series'}),selected=svg('path',{class:'hs-active'});
  graph.append(path,selected);
  const coordinates=[];
  let line='',gap=true;
  const scaled=Number.isFinite(high-low)?v=>(v-low)/(high-low):v=>(v/2-low/2)/(high/2-low/2);
  for(const [j,{version,value}] of points.entries()){
    const left=j/(points.length-1);
    if(!Number.isFinite(value)){gap=true;coordinates.push(null);continue}
    const y=low===high?33:52-38*scaled(value),x=12+528*left;
    line+=(gap?'M':'L')+x+' '+y;gap=false;
    coordinates.push(x+' '+y);
    const index=points.length-1-j;
    const button=action('',()=>select(Math.max(0,index-1)),'hs-point');
    button.title=historyName(version)+' · '+historyTime(version)+' · '+value;
    button.setAttribute('aria-label',button.title);
    button.style.left=(x/552*100)+'%';button.style.top=y+'px';
    button.dataset.version=index;
    root.append(button);
  }
  path.setAttribute('d',line);
  return {root,highlight(index){
    const j=points.length-2-index;
    const a=coordinates[j],b=coordinates[j+1];
    selected.setAttribute('d',a&&b?'M'+a+'L'+b:'');
    for(const point of root.querySelectorAll('.hs-point')){
      const n=Number(point.dataset.version);
      point.classList.toggle('hs-lit',n===index||n===index+1);
    }
  }};
}

function historyResults(ui,result,task,setup){
  const {dialog,content,footer,message}=ui;
  const {intervals,tab,range,series}=result;
  const reviewed=intervals.filter(step=>step.report);
  const total=reviewed.reduce((sum,step)=>sum+step.report.items.length,0);
  const summary=element('div','hs-heading');
  const title=element('h3','',(result.example?'Example · ':'')+range);
  summary.append(title,element('small','',reviewed.length+' of '+intervals.length+' intervals compared · '+
    auditNumber(total)+(total===1?' change':' changes')));
  const restart=action('Change range',setup,'outline','Pencil');
  const grid=element('div','hs-grid');
  const rail=element('div','hs-rail'),pane=element('div','hs-detail');
  rail.setAttribute('role','group');rail.setAttribute('aria-label','Version intervals');
  grid.append(rail,pane);
  const amounts=checkBox('Include numbers and logical values in Excel');
  const excel=historyAction(ui,'Excel report',()=>{
    task.guard();
    download('Version changes.xlsx',snapshotReportBytes(historyReport(result,amounts.el.checked)),officeMime(false));
  },'outline','Sheet');
  const compare=historyAction(ui,'Compare with current…',async()=>{
    const selected=index,step=intervals[selected],focus=entry;
    task.guard();
    const file=await savedVersionFile(step.earlier);
    requireAgentRevision(task.ticket,task.signal,task.guard);
    if(index!==selected||focus!==entry)return;
    dialog.close();
    agentWorkbench('rangeCompare',{changeEarlier:{file},historyRange:range});
  },'primary','ArrowLeftRight');
  compare.title='Use the earlier version of this interval as a baseline for the open workbook.';
  footer.append(amounts.row,element('div','grow'),excel,compare);
  const plot=historyPlot(series,n=>select(n,true));
  if(plot)content.append(plot.root);
  const caption=element('p','hs-legend',result.example?'Five practice versions. Choose an interval, then Explain interval to check its inputs. The examples stay separate from your saved versions.':
    'Earlier → later. Times mark local snapshots. Recalculated results can change without a formula edit.');
  content.prepend(group(summary,restart));
  content.append(grid,caption);
  let index,entry;
  for(const [j,{earlier,later,report}] of intervals.entries()){
    const n=report?.items.length;
    const option=action('',()=>select(j),'hs-interval');
    const text=element('div');
    text.append(element('b','',historyName(earlier)),element('small','',historyTime(earlier)));
    const count=element('span','',report?auditNumber(n):'—');
    option.append(text,count);
    option.dataset.state=!report?'gap':n?'changes':'same';
    option.title=versionCaption(intervals[j])+' · '+(report?n+(n===1?' change':' changes'):'Unavailable');
    option.setAttribute('aria-label','Interval '+(j+1)+' · '+option.title);
    rail.append(option);
  }
  function select(n,scroll=false){
    message.textContent='';index=n;entry=null;
    const step=intervals[index],r=step.report;
    plot?.highlight(index);
    Array.from(rail.children).forEach((item,i)=>item.setAttribute('aria-pressed',String(i===n)));
    if(scroll)rail.children[n].scrollIntoView({block:'nearest',inline:'nearest'});
    const label=element('div','hs-label');
    label.append(element('small','','Interval '+(n+1)+'   /   '+historyTime(step.earlier)+' → '+historyTime(step.later)),
      element('h4','',versionCaption(step)));
    label.setAttribute('role','status');
    pane.replaceChildren(label);
    if(r&&series.length){
      const first=series[n+1].value,last=series[n].value;
      if(first!=null&&last!=null&&Number.isFinite(last-first)){
        const signed=last-first,fmt=changeFormatter(agentScope(),range);
        const amount=element('strong','hs-delta',signed?fmt(signed,true):'No change');
        amount.dataset.sign=Math.sign(signed);amount.title=String(signed);
        const numbers=element('div','hs-numbers');
        numbers.append(amount,element('small','',fmt(first)+' → '+fmt(last)));
        label.append(numbers);
      }
    }
    if(!r){
      pane.append(element('p','hs-empty','Interval unavailable. A version could not be read or this range was unavailable. Check sheet names, visibility, protection and spills. No comparisons cross this gap.'));
      return;
    }
    if(!r.items.length){
      pane.append(element('p','hs-empty','The inputs, formulas and results in this range match.'));
      return;
    }
    const controls=element('div','hs-filters'),list=element('div','hs-changes'),detail=element('div','hs-inspect');
    list.setAttribute('role','group');list.setAttribute('aria-label','Changed cells');
    const paging=element('div','hs-paging'),status=element('small');
    const back=action('',()=>{page--;draw()},'','ChevronLeft');
    const forward=action('',()=>{page++;draw()},'','ChevronRight');
    for(const [btn,label] of [[back,'Previous cells'],[forward,'Next cells']])btn.setAttribute('aria-label',label);
    paging.append(status,back,forward);
    const head=element('div','hs-columns');
    head.append(...['Cell','Earlier','Later'].map(v=>element('small','',v)));
    pane.append(controls,head,list,paging,detail);
    let rows=r.items,page=0;
    const count=5;
    const filters=[['all','All',r.items.length],['inputs','Inputs',r.inputs],['formulas','Formulas',r.formulas],
      ['results','Results',r.results],['errors','Errors',r.newErrors+r.clearedErrors]];
    for(const [key,name,length] of filters){
      if(!length&&key!=='all')continue;
      const btn=action(name+' ('+length+')',()=>{
        rows=rangeReviewItems(r.items,key);page=0;
        for(const option of controls.children)option.setAttribute('aria-pressed',String(btn===option));
        draw();
      });
      btn.setAttribute('aria-pressed',String(key==='all'));
      controls.append(btn);
    }
    function inspect(item){
      entry=item;
      for(const [i,row] of Array.from(list.children).entries())row.setAttribute('aria-pressed',String(item===rows[page*count+i]));
      detail.replaceChildren();
      const jump=historyAction(ui,item.address,()=>{
        task.guard();goTo(tab+'!'+item.address);dialog.close();
      },'hs-jump','ArrowUpRight');
      jump.title='Go to '+item.address+' in the open workbook';
      const header=element('div','hs-caption');
      header.append(jump,element('small','',rangeReviewLabel(item)));
      if(item.numeric||changeCalendarAddress(item)){
        const explain=historyAction(ui,'Explain interval…',()=>{
          task.guard();historyExplanation(task,step,tab,item);
        },'outline','ChartColumn');
        header.append(explain);
      }
      detail.append(header);
      const excerpt=element('div','hs-sources');
      for(const [label,part] of [['Earlier',item.earlier],['Later',item.later]]){
        if(part.formula||part.text!=null||historyDisplay(part).length>14){
          excerpt.append(element('small','',label),element('code','',
            (part.formula?part.formula+'\n':'')+historyDisplay(part)));
        }
      }
      if(excerpt.childNodes.length)detail.append(excerpt);
      else if(!result.reveal&&(item.formulaChanged||item.earlier.kind==='text'||item.later.kind==='text'))
        detail.append(element('p','','To see text and formulas, choose Change range and enable excerpts.'));
    }
    function draw(){
      list.replaceChildren();
      const start=page*count,slice=rows.slice(start,start+count);
      for(const item of slice){
        const button=action('',()=>inspect(item),'hs-change');
        button.setAttribute('aria-label',item.address+' · '+rangeReviewLabel(item));
        const pair=[item.earlier,item.later].map(historyDisplay);
        button.title=rangeReviewLabel(item)+' · '+pair.join(' → ');
        const address=element('span');
        address.append(element('code','',item.address),element('small','',rangeChangeLabels[item.kind]));
        button.append(address,...pair.map(value=>element('code','',value)));
        if(item.newError)button.classList.add('hs-error');
        list.append(button);
      }
      paging.hidden=rows.length<=count;
      status.textContent=(start+1)+'–'+(start+slice.length)+' of '+rows.length;
      back.disabled=!start;forward.disabled=start+slice.length>=rows.length;
      inspect(slice[0]);
    }
    draw();
  }
  const initial=result.example&&intervals.length===5?4:Math.max(0,intervals.findIndex(v=>v.report?.items.length));
  select(initial,true);
  restart.focus({preventScroll:true});
}

function historyExplanation(parent,interval,tab,item){
  const ui=panel('Explain interval',null),{dialog,content,footer,message}=ui;
  dialog.classList.add('agent-workbench','hs-explain');
  const control=new AbortController(),{signal}=control;
  const task={ticket:parent.ticket,signal,guard(){
    requireAgentRevision(parent.ticket,parent.signal,parent.guard);
    agentRequire(dialog.open&&!signal.aborted,'The interval is closed.');
  }};
  dialog.addEventListener('close',()=>control.abort());
  const caption=versionCaption(interval);
  const run=(...args)=>historyAction(ui,...args);
  const note=text=>element('p','aw-explain',text);
  const back=action('Back to changes',()=>dialog.close(),'outline','ArrowLeft');
  const calendar=changeCalendarAddress(item);
  const permit=checkBox(calendar?'Allow formula access and show calendar results and numeric inputs in both versions.':
    'Allow formula access and show values along visible paths in both versions.');
  const formula=checkBox('Include one revised formula.',item.formulaChanged);
  const replacement=checkBox('Test one formula replaced by an input, or the reverse.');
  const cancel=action('Stop',()=>dialog.close(),'outline','X');
  const badge=element('small','hs-pair',caption);
  const view=element('div','aw-view');
  const start=run('Explain change',async()=>{
    task.guard();
    agentRequire(permit.el.checked,'Allow formula access before explaining this interval.');
    const progress=note('Opening both versions…');
    progress.setAttribute('role','status');
    view.replaceChildren(progress);
    footer.replaceChildren(cancel);cancel.focus();
    try{
      const {after,state}=await explainInterval(interval,tab,item,formula.el.checked,task,text=>progress.textContent=text,replacement.el.checked);
      task.guard();
      const bottom=(label,...buttons)=>footer.replaceChildren(element('small','aw-note',label),...buttons);
      const jump=address=>element('code','hs-location',address);
      view.replaceChildren();
      withRevision(after,()=>changeResults({view,scope:agentScope({formulas:true}),note,jump,bottom,run,
        historical:{caption,back}},state,task.guard));
      back.focus({preventScroll:true});
    }catch(error){
      if(!signal.aborted){
        setup();
        message.textContent=error.message||'Could not explain the change.';
      }
    }
  },'primary','ChartColumn');
  function setup(){
    permit.el.checked=false;
    view.replaceChildren(element('h3','',tab+'!'+item.address+'   ·   '+(calendar?'Compare '+item.earlier.kind+' results':item.earlier.value+' → '+item.later.value)),
      note('Recalculate every combination in both versions. This is a read-only comparison. Neither version will be restored.'),
      permit.row,formula.row,replacement.row);
    footer.replaceChildren(back,element('div','grow'),start);
  }
  content.append(badge,view);setup();ui.open(permit.el);
}
