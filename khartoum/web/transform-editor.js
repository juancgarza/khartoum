"use strict";
const transformGroups=[
  ['Columns',['keep','drop','rename','reorder','type','text','replace','fill','errors','split','combine']],
  ['Rows',['filter','parameter','sort','distinct','slice','reverse','removeEmpty','removeErrors']],
  ['Add column',['index','constant','extract','duplicate','date','rank','if','formula']],
  ['Reshape',['group','pivot','unpivot','promote','demote','transpose']],
  ['Combine',['append','join','joinSummary','joinFlat','cross']]
];
function transformPreview(host,frame,selected,onChange,profile){
  const {rows,cols}=transformShape(frame),grid=element('div','query-grid');
  const table=element('table'),head=table.createTHead().insertRow(),body=table.createTBody();
  table.setAttribute('aria-label','Query preview');
  head.append(element('th','','#'));
  const buttons=[];
  function mark(){
    for(let i=0;i<cols;i++){
      const index=selected.indexOf(frame.columns[i]);
      buttons[i].setAttribute('aria-pressed',String(index!==-1));
      buttons[i].lastChild.textContent=index===-1?'':String(index+1);
    }
    onChange();
  }
  for(const [i,name] of frame.columns.entries()){
    const th=element('th'),info=profile[i],type=profileType(info);
    const col=action('',()=>{
      const at=selected.indexOf(name);
      if(at===-1)selected.push(name);else selected.splice(at,1);
      mark();
    },'query-heading');
    col.setAttribute('aria-label','Select '+name);
    col.append(element('b','',name),element('small','',type+' · '+info.distinct.toLocaleString()+' distinct'),
      element('small',info.errors?'query-error':'',info.empty.toLocaleString()+' empty · '+info.errors.toLocaleString()+' errors'),element('i'));
    col.title=name+' · '+type+' · '+info.distinct+' distinct · '+info.empty+' empty · '+info.errors+' errors';
    th.append(col);head.append(th);buttons.push(col);
  }
  const pageSize=Math.min(100,Math.max(10,Math.floor(4000/cols)));
  const back=action('Previous',()=>show(offset-pageSize)),forward=action('Next',()=>show(offset+pageSize));
  const label=element('small'),clear=action('Clear selection',()=>{selected.length=0;mark()});
  const inspect=action('Column profile…',()=>columnProfilePanel(
    profileQuerySource(frame,'Query preview',selected[0],(i,j)=>{
      show(Math.floor(i/pageSize)*pageSize);
      const cell=body.rows[i-offset]?.cells[j+1];
      if(cell){cell.tabIndex=-1;cell.focus();cell.scrollIntoView({block:'center',inline:'nearest'})}
    }),profile),'outline');
  const pager=group(label,element('div','grow'),inspect,clear,back,forward);pager.classList.add('query-pages');
  let offset=0;
  function show(first){
    offset=Math.max(0,first);
    const end=Math.min(rows,offset+pageSize);
    body.replaceChildren();grid.scrollTop=0;
    for(let i=offset;i<end;i++){
      const row=body.insertRow();
      row.append(element('th','',i+1));
      for(let j=0;j<cols;j++){
        const raw=frame.cells[i*cols+j],td=row.insertCell();
        td.textContent=raw?transformText(raw):'null';
        td.className=raw?'query-'+raw[0]:'query-null';
        if(td.textContent.length>20)td.title=td.textContent;
      }
    }
    back.disabled=offset===0;forward.disabled=end>=rows;back.hidden=forward.hidden=rows<=pageSize;
    label.textContent=(rows?((offset+1).toLocaleString()+'–'+end.toLocaleString()+' of '):'')+rows.toLocaleString()+' rows · '+cols+' columns';
  }
  grid.append(table);host.replaceChildren(grid,pager);
  show(0);mark();
}
function transformStepLabel(step){
  const mode=step.op==='split'?(step.mode==='rows'?'Into rows':'Into columns'):[...transformJoins,...transformAggregates,...transformTypes,...transformTests,...transformTextModes].find(([key])=>key===step.mode)?.[1];
  const details=[step.fields?.join(', '),mode,step.labels?.join(', '),step.other&&transformLabel(step.other)].filter(Boolean);
  if(step.op==='cases')details.push((step.args.length-1)/4+' conditions');
  if(step.op==='extract')details.push('Item '+(step.count+1)+' from '+(step.mode==='last'?'end':'start'));
  if(step.op==='slice')details.push(step.mode+' '+step.count);
  if(step.op==='date'){
    const action=queryDateOperations.get(step.mode);
    if(!details.includes(action))details.push(action);
    if(queryWeekModes.has(step.mode))details.push(queryWeekStarts[step.count||0]);
    if(step.mode.startsWith('Add'))details.push(step.count);
  }
  if(step.op==='formula')details.push(step.args[0]);
  if(step.op==='parameter')details.push(step.args[0]+' · row '+(step.count+1));
  return details.join(' · ');
}
function transformEditor({sheet:owner,connection,copy,from}={}){
  if(from)return chooseTransformSource({from},source=>transformEditor({copy:{source,steps:[]}}));
  let plan=structuredClone(owner?.query?.plan||connection?.plan||copy||{source:transformInitialSource(),steps:[]});
  const initial=book;
  let selection=[],at=plan.steps.length,frame,controller,session,busy=false;
  const name=textInput('Query name',owner?.name||connection?.name||uniqueName('Query'));
  const load=selectInput('Load to',owner?[['edit','Update '+owner.name]]:connection?[['save','Connection only']]:
    [['sheet','Linked worksheet'],['table','Linked Excel table'],['save','Connection only'],['values','Values only']]);
  const ui=panel('Get & Transform','Load',async()=>{
    if(initial!==book)throw Error('Reopen the editor to work with this workbook.');
    const title=name.value.trim();
    if(!title)throw Error('Enter a query name.');
    if(busy)return false;
    if(!frame||at!==plan.steps.length){
      if(!await preview(plan.steps.length))return false;
    }
    session.currentRevision();validTransform(plan);
    const query={source:'transform',plan};
    if(load.value==='save')saveTransform(title,plan,connection);
    else{
      if(load.value!=='values')transformDependencies(plan,owner);
      const result=transformResult(frame);
      if(owner){
        if(!book.sheets.includes(owner))throw Error('The output sheet was removed.');
        change(()=>updateQuerySheet(owner,result,query));
        notice('Updated '+owner.name+' · '+result.rows.length.toLocaleString()+' rows');
      }else if(load.value==='table')addQueryTable(result,plan,title);
      else addQuerySheet(result,load.value==='values'?null:query,title);
    }
  });
  ui.dialog.classList.add('transform-editor');
  ui.dialog.addEventListener('close',()=>controller?.abort());
  name.disabled=!!owner;load.disabled=!!owner||!!connection;
  function setSubmit(){
    ui.ok.textContent=load.value==='save'?'Save connection':owner?'Update sheet':'Load';
    ui.ok.disabled=busy||!frame;
  }
  load.onchange=setSubmit;
  const src=action('Change source',()=>changeSource(),'outline','Database');
  const srcName=element('span','query-source'),reload=action('Refresh preview',()=>preview(at),'outline','RefreshCw');
  const advanced=action('Advanced M',()=>advancedQueryDialog(plan,name.value,next=>{
    transformDependencies(next,owner,connection);
    plan=next;selection=[];preview(plan.steps.length);
  }),'outline','FileCode');
  const top=group(src,srcName,element('div','grow'),advanced,reload);top.classList.add('query-source-row');
  const toolbar=group(),pickers=[];
  toolbar.classList.add('query-toolbar');
  for(const [title,ops] of transformGroups){
    const picker=selectInput(title,[['',title+'…'],...ops.map(key=>[key,transformActions[key]])]);
    picker.onchange=()=>{
      const op=picker.value;picker.value='';
      if(op)editStep(op,at,false);
    };
    toolbar.append(picker);pickers.push(picker);
  }
  const result=element('div','query-result'),rail=element('aside','query-rail'),steps=element('div','query-steps');
  const status=element('small','query-status');
  status.setAttribute('role','status');
  const below=group(name,load);
  below.classList.add('query-destination');ui.footer.prepend(below);
  const main=element('div','query-main');rail.append(element('div','caption','Applied steps'),steps);
  main.append(result,rail);
  ui.content.append(top,toolbar,main,status);
  const last=()=>at===plan.steps.length;
  function currentStatus(){
    if(!frame)return;
    const message=last()?'Select column headings to use them in a step.':'Showing step '+at+' of '+plan.steps.length+'. New steps insert here. Load uses the final result.';
    status.textContent=selection.length?selection.length+' selected · '+selection.join(', '):message;
    status.title=status.textContent;
  }
  function setBusy(on){
    busy=on;
    for(const picker of pickers)picker.disabled=on||!frame;
    src.disabled=advanced.disabled=on;reload.disabled=false;
    reload.lastChild.textContent=on?'Stop':'Refresh preview';
    reload.onclick=()=>on?controller?.abort():preview(at);
    result.setAttribute('aria-busy',String(on));setSubmit();
  }
  function showSteps(reveal=false){
    srcName.textContent=transformLabel(plan.source);srcName.title=srcName.textContent;
    steps.replaceChildren();
    for(const [i,step] of [null,...plan.steps].entries()){
      const title=step?transformActions[step.op]:'Source';
      const description=step?transformStepLabel(step):srcName.textContent;
      const pick=action('',()=>preview(i),'query-step');
      pick.setAttribute('aria-label','Preview '+i+' '+title);pick.title=description||title;
      pick.append(element('span','',i+' · '+title));
      if(description)pick.append(element('small','',description));
      const root=element('div','query-stage');root.append(pick);
      pick.setAttribute('aria-current',String(i===at));
      if(i===at){
        root.classList.add('current-step');
        const tools=group();
        const move=by=>{
          const index=i-1;const sorted=plan.steps.slice();
          [sorted[index],sorted[index+by]]=[sorted[index+by],sorted[index]];
          plan.steps=sorted;preview(i+by);
        };
        const edit=action('Edit',()=>step?editStep(step.op,i-1,true):changeSource());
        if(!step||!['reverse','promote','demote','transpose'].includes(step.op))tools.append(edit);
        if(step){
          const up=action('Up',()=>move(-1)),down=action('Down',()=>move(1));
          up.disabled=i===1;down.disabled=i===plan.steps.length;
          tools.append(up,down,action('Delete',()=>{plan.steps.splice(i-1,1);preview(Math.min(i,plan.steps.length))}));
        }
        if(tools.children.length)root.append(tools);
      }
      steps.append(root);
    }
    if(reveal){
      const target=steps.querySelector('.current-step');
      if(target&&target.offsetLeft+target.offsetWidth>steps.clientWidth+steps.scrollLeft)steps.scrollLeft=target.offsetLeft+target.offsetWidth-steps.clientWidth;
      else if(target&&target.offsetLeft<steps.scrollLeft)steps.scrollLeft=target.offsetLeft;
      if(target&&target.offsetTop+target.offsetHeight>steps.clientHeight+steps.scrollTop)steps.scrollTop=target.offsetTop+target.offsetHeight-steps.clientHeight;
      else if(target&&target.offsetTop<steps.scrollTop)steps.scrollTop=target.offsetTop;
    }
  }
  function start(){
    controller?.abort();controller=new AbortController();
    session=transformationSession({signal:controller.signal,owner});return session;
  }
  async function preview(index){
    at=index;frame=null;setBusy(true);showSteps(true);
    result.replaceChildren(element('p','query-placeholder','Reading data…'));status.textContent='Running '+index+' steps in Blood…';
    ui.message.textContent='';
    const run=start();
    try{
      const partial={source:plan.source,steps:plan.steps.slice(0,index)};
      transformDependencies(partial,owner,connection);
      const next=await run.run(partial);
      if(session!==run||!ui.dialog.open)return false;
      frame=next;selection=selection.filter(v=>frame.columns.includes(v));
      const stats=next.cells.length>16000?
        await transformInWorker({frame:next},controller.signal,0,'profile'):profileColumns(next);
      if(session!==run||!ui.dialog.open)return false;
      transformPreview(result,frame,selection,currentStatus,stats);return true;
    }catch(e){
      if(session!==run)return false;
      frame=null;ui.message.textContent=e.message||String(e);
      status.textContent='Choose Source or an earlier step to repair the query.';
      result.replaceChildren(element('p','query-placeholder','No results to preview.'));return false;
    }finally{if(session===run)setBusy(false)}
  }
  function changeSource(){
    chooseTransformSource({currentSource:plan.source,owner,connection},source=>{
      plan.source=source;selection=[];preview(plan.steps.length);
    });
  }
  async function editStep(op,index,editing){
    const previous=editing?plan.steps[index]:null;
    if(!editing&&plan.steps.length>=64){ui.message.textContent='Use up to 64 steps.';return}
    if(editing&&!(await preview(index)))return;
    const basis=frame,run=session;
    if(!basis||!ui.dialog.open)return;
    function apply(step){
      if(!ui.dialog.open||run!==session)throw Error('Preview the current step again.');
      const next=plan.steps.slice();
      next.splice(index,Number(editing),step);validTransform({source:plan.source,steps:next});
      plan.steps=next;
      preview(index+1);
    }
    if(['promote','demote','transpose','reverse'].includes(op)){apply({op});return}
    function settings(extra){
      transformStepPanel({op,frame:basis,chosen:selection.slice(),previous,...extra},apply);
    }
    if(['append','join','joinSummary','joinFlat','cross','parameter'].includes(op)){
      chooseTransformSource({currentSource:previous?.other,owner,connection,merge:true,self:op!=='append'},async (other,active)=>{
        transformDependencies({source:other,steps:[]},owner,connection);
        if(op==='append')return apply({op,other});
        const second=other.kind==='current'?basis:await run.source(other);
        if(!active()||!ui.dialog.open||run!==session)return;
        settings({other,second});
      });
    }else settings();
  }
  ui.open();preview(at);
}
