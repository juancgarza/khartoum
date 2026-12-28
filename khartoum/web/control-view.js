"use strict";
// Worksheet form controls and text shapes use the same anchors and drag
// behavior as pictures. Keep their edit handles outside small hit targets.
function objectFrame(kind,p,index,edit,body,paper){
  const field=kind==='control'?'controls':'shapes';
  const frame=element('div','sheet-object '+kind+'-frame');
  frame.dataset[kind]=index;frame.append(body);
  if(paper){frame.classList.add('paper-object');return frame}
  const locked=isRestricted(current(),'objects');
  const label=kind==='control'?p.name:p.name||'Shape';
  const title='Edit '+label;
  const modify=()=>edit(index);
  frame.tabIndex=0;frame.setAttribute('role','group');frame.setAttribute('aria-label',label);
  frame.oncontextmenu=e=>{e.preventDefault();e.stopPropagation();attempt(modify)};
  const drag=e=>{if(!locked)pictureDrag(e,frame,index,field)};
  if(!locked){
    const tools=element('div','object-tools');
    const grip=element('span','object-grip','⠿');grip.title='Move '+label;grip.onpointerdown=drag;
    const resize=element('div','chart-resize object-size');resize.title='Resize '+label;resize.onpointerdown=drag;
    tools.append(grip,button(title,'SquarePen',modify));
    frame.append(tools,resize);
  }
  if(kind==='shape')bindDrawingLink(frame,p,frame.querySelector('.object-tools'));
  frame.onkeydown=e=>{
    if(e.target!==frame||e.ctrlKey||e.metaKey)return;
    const step={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowDown:[0,1],ArrowUp:[0,-1]}[e.key];
    if(!step&&!['Enter','Delete','Backspace','Escape'].includes(e.key))return;
    e.preventDefault();e.stopPropagation();
    attempt(()=>{
      if(step)moveObject(field,index,{x:Math.max(0,Math.min(maxCols-1,p.x+step[0])),y:Math.max(0,Math.min(maxRows-1,p.y+step[1]))});
      else if(e.key==='Enter')modify();
      else if(e.key==='Escape')focusGrid();
      else{change(()=>current()[field].splice(index,1),true);focusGrid()}
    });
  };
  return frame;
}
function moveObject(field,index,patch){
  const next={...current()[field][index],...patch};
  validateObjectAnchor(next);
  change(()=>current()[field][index]=next,true);
  const key=field==='controls'?'control':'shape';
  $('charts').querySelector('[data-'+key+'="'+index+'"]')?.focus({preventScroll:true});
}
function renderControl(p,index,paper=false,budget){
  const state=controlState(p),k=p.kind;
  const title=p.caption||p.name,body=element('div','control-body control-'+k);
  const locked=paper||state.locked||!state.target&&isRestricted(current(),'objects');
  const update=(n,part='input,select,button')=>{
    try{
      useControl(index,n);
      const el=$('charts').querySelector('[data-control="'+index+'"]');
      (el?.querySelector(part)||el)?.focus({preventScroll:true});
    }catch(error){notice(error.message);drawCharts();placeOverlays();focusGrid()}
  };
  if(state.problem)body.title=state.problem;
  else if(state.link)body.title=title+' · '+state.link;
  if(formToggle(k)){
    const label=element('label'),box=element('input');
    box.type=k==='Radio'?'radio':'checkbox';box.checked=state.on;
    if(k==='CheckBox')box.indeterminate=state.value===2;
    if(k==='Radio')box.name='kh-choice-'+book.index+'-'+p.group;
    box.disabled=!!locked;box.setAttribute('aria-label',title);
    box.onchange=()=>update(k==='Radio'?state.ordinal:Number(box.checked));
    label.append(box);
    if(p.caption)label.append(element('span','',p.caption));
    body.append(label);
  }else if(formPicker(k)){
    let values=[];
    try{values=formChoices(p,book.index,budget)}catch(e){body.title=e.message}
    const picker=selectInput(title,values.map((v,i)=>[i+1,v]),state.value);
    if(k==='List')picker.size=Math.max(2,Math.min(20,Math.floor(p.height/21)));
    picker.disabled=!!locked||!values.length;
    picker.onchange=()=>update(+picker.value);
    body.append(picker);
  }else if(k==='Scroll'){
    const slider=element('input'),shown=element('output','slider-value',state.value);
    slider.type='range';slider.setAttribute('aria-label',title);
    slider.min=p.min;slider.max=p.max;slider.step=p.step;slider.value=state.value;
    slider.oninput=()=>shown.value=slider.value;
    slider.onchange=()=>update(+slider.value);
    slider.onkeydown=e=>{
      if(!['PageDown','PageUp'].includes(e.key))return;
      e.preventDefault();
      update(Math.max(p.min,Math.min(p.max,state.value+(e.key==='PageDown'?-1:1)*p.page)));
    };
    slider.disabled=!!locked;
    body.classList.toggle('vertical',!p.horizontal);
    body.append(slider,shown);
  }else if(k==='Spin'){
    for(const sign of [1,-1]){
      const label=sign===1?'Increase ':'Decrease ';
      const el=action(sign===1?'▴':'▾',()=>update(Math.min(p.max,Math.max(p.min,state.value+sign*p.step)),sign===1?'.plus':'.minus'),
        sign===1?'plus':'minus');
      el.setAttribute('aria-label',label+title);el.title=label+title+' · '+state.value;
      el.disabled=!!locked||(sign===1?state.value>=p.max:state.value<=p.min);
      body.append(el);
    }
  }else if(k==='Button'){
    const run=action(title,()=>p.script?openControlScript(p):controlPanel(index));
    run.title=p.script?'Review '+p.script+' before running':'Assign a Blood macro';
    run.disabled=paper;body.append(run);
  }else if(p.caption)body.append(element('span','',p.caption));
  const frame=objectFrame('control',p,index,controlPanel,body,paper);
  if(k==='GBox')frame.classList.add('object-group');
  return frame;
}
