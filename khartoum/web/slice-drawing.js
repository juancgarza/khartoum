"use strict";
// Search, scroll position and keyboard anchors are transient. Only a filter
// change belongs in workbook history.
const slicerUI=new WeakMap();
function sliceButtons(el,v,cache,state,ui,apply,paper){
  const {items}=state;
  const find=textInput('Search '+v.caption,ui.query||'','search');
  find.placeholder='Search';find.className='slice-search';
  const list=element('div','slice-items'),more=element('div','slice-page');
  list.style.setProperty('--count',v.columns);
  const limit=500;
  let matches;
  function paint(){
    const start=ui.page*limit;
    list.replaceChildren();more.replaceChildren();more.hidden=matches.length<=limit;
    const step=by=>{ui.page+=by;ui.scroll=0;paint()};
    if(!more.hidden){
      const prev=button('Previous items','ChevronLeft',()=>step(-1)),next=button('Next items','ChevronRight',()=>step(1));
      prev.disabled=!start;next.disabled=start+limit>=matches.length;
      more.append(prev,element('small','',(start+1)+'–'+Math.min(start+limit,matches.length)+' / '+matches.length),next);
    }
    for(const j of matches.slice(start,start+limit)){
      const item=items[j],pick=element('button','slice-option',item.label);
      pick.dataset.item=j;pick.title=item.label+(item.enabled?'':' · No matching records');
      pick.setAttribute('aria-pressed',String(item.selected));
      pick.classList.toggle('empty',!item.enabled);
      pick.onclick=e=>attempt(()=>{
        const multi=cmdKey(e)||ui.multi;
        if(!multi&&item.selected&&state.active&&items.filter(c=>c.selected).length===1&&!e.shiftKey)return;
        const chosen=new Set(multi&&state.active?items.filter(c=>c.selected):[]);
        if(e.shiftKey&&ui.anchor!=null){
          const from=matches.indexOf(ui.anchor),to=matches.indexOf(j);
          if(from>=0)for(const k of matches.slice(Math.min(from,to),Math.max(from,to)+1))chosen.add(items[k]);
          else chosen.add(item);
        }else{
          ui.anchor=j;
          if(chosen.has(item))chosen.delete(item);else chosen.add(item);
        }
        ui.scroll=list.scrollTop;
        apply(chosen.size===items.length?[]:Array.from(chosen),null,'[data-item="'+j+'"]');
      });
      list.append(pick);
    }
    if(!matches.length)list.append(element('small','','No matches'));
    if(ui.scroll&&!paper)requestAnimationFrame(()=>list.scrollTop=ui.scroll);
  }
  function filter(){
    const search=sliceKey(paper?'':find.value);
    matches=seq(items.length).filter(j=>sliceKey(items[j].label).includes(search));
    if(paper||!ui.page||ui.page*limit>=matches.length)ui.page=0;
    paint();
  }
  find.oninput=()=>{ui.query=find.value;ui.page=ui.scroll=0;filter()};
  find.onkeydown=e=>{
    if(e.key==='Escape'&&find.value){e.stopPropagation();find.value='';find.oninput()}
    if(e.key==='ArrowDown'){e.preventDefault();list.querySelector('button')?.focus()}
  };
  if(!paper&&items.length>6&&v.height>134)el.append(find);
  else find.value=ui.query='';
  el.append(list,more);filter();
}
function timelineDate(serial){
  const [year,month,day]=filterDateParts(serial);
  return day+' '+pivotMonthNames[month-1]+' '+year;
}
// Use month indices for calendar arithmetic and Excel serials for day spans,
// including the compatibility day at 60 and dates crossing a leap year.
function timelinePeriod(day,level){
  if(level===3)return day;
  const [y,m]=filterDateParts(day);
  return Math.floor((12*y+m-1)/[12,3,1][level]);
}
function timelineStart(period,level){
  if(level===3)return period;
  const month=period*[12,3,1][level];
  if(month>=120000)return 2958466;
  return excelDate(Math.floor(month/12)+'-'+(month%12+1)+'-01');
}
function sliceTimeline(el,v,cache,state,ui,apply,paper){
  if(!Number.isFinite(state.lo))throw Error('No dates');
  const {level}=v,first=timelinePeriod(state.lo,level),last=timelinePeriod(state.hi,level);
  const period=n=>timelineStart(n,level),range=cache.range;
  const size=Math.max(1,Math.floor((v.width-62)/(level===0?54:43)));
  const until=Math.max(first,last-size+1);
  const summary=element('div','slice-summary'),label=element('span');
  const select=selectInput('Time level',timelineLevels.map((t,i)=>[i,t]),level);
  select.onchange=()=>attempt(()=>{delete ui.pos;moveSlicer(+el.dataset.slicer,{level:+select.value})});
  const track=element('div','time-track'),rail=element('div','time-rail');
  const setStart=p=>{ui.pos=Math.max(first,Math.min(until,p))};
  const back=button('Earlier dates','ChevronLeft',()=>{setStart(ui.pos-size);paint()});
  const forward=button('Later dates','ChevronRight',()=>{setStart(ui.pos+size);paint()});
  const bar=textInput('Scroll timeline','','range');bar.min=first;bar.max=until;
  bar.oninput=()=>{setStart(+bar.value);paint()};
  bar.hidden=first===until;
  summary.append(label,select);track.append(back,rail,forward);
  el.append(summary,track,bar);
  setStart(ui.pos??(range?timelinePeriod(range[0],level):first));
  let drag;
  function mark(span){
    const text=span?timelineDate(span[0])+(span[1]>span[0]+1?' – '+timelineDate(span[1]-1):''):'All periods';
    label.textContent=text;label.title=text;
    for(const part of rail.children){
      const index=+part.dataset.period;
      part.setAttribute('aria-pressed',String(!!span&&period(index)<span[1]&&period(index+1)>span[0]));
    }
  }
  function join(from,to){return [period(Math.min(from,to)),period(Math.max(from,to)+1)]}
  function paint(){
    rail.replaceChildren();bar.value=ui.pos;
    back.disabled=ui.pos===first;forward.disabled=ui.pos===until;
    for(let j=ui.pos;j<=Math.min(last,ui.pos+size-1);j++){
      const start=period(j),[year,m,d]=filterDateParts(start);
      const item=element('button','time-step');
      const key=level===3?pivotMonthNames[m-1]:level===0?'':String(year);
      const name=[year,'Q'+(1+Math.floor((m-1)/3)),pivotMonthNames[m-1],d][level];
      item.title=timelineDate(start)+' – '+timelineDate(period(j+1)-1);
      item.setAttribute('aria-label',level===3?timelineDate(start):name+(key?' '+key:''));
      item.append(element('small','',key),element('b','',name));item.dataset.period=j;
      item.onclick=e=>{
        if(e.detail!==0)return;
        const anchor=e.shiftKey?ui.from??j:j;
        ui.from=anchor;
        attempt(()=>apply([],join(anchor,j),'[data-period="'+j+'"]'));
      };
      item.onpointerdown=e=>{
        if(e.button!==0)return;
        const from=e.shiftKey?ui.from??j:j;
        drag={from,to:j};rail.setPointerCapture(e.pointerId);mark(join(from,j));
      };
      rail.append(item);
    }
    mark(range);
  }
  rail.onpointermove=e=>{
    if(!drag)return;
    const box=rail.getBoundingClientRect();
    drag.to=ui.pos+Math.max(0,Math.min(rail.childElementCount-1,Math.floor((e.clientX-box.left)*rail.childElementCount/box.width)));
    mark(join(drag.from,drag.to));
  };
  rail.onpointercancel=()=>{drag=null;mark(range)};
  rail.onpointerup=()=>{
    if(!drag)return;
    const {from,to}=drag;drag=null;ui.from=from;
    attempt(()=>apply([],join(from,to),'[data-period="'+to+'"]'));
  };
  paint();
}
function renderSlicer(v,index,paper=false){
  const cache=sliceCache(v),el=element('div','slice-frame'),grip=element('div','slice-header');
  const timeline=!!cache?.timeline;
  const ui=paper?{}:slicerUI.get(v)||{};
  if(!paper)slicerUI.set(v,ui);
  el.tabIndex=0;el.dataset.slicer=index;el.role='group';
  el.setAttribute('aria-label',(timeline?'Timeline':'Slicer')+' · '+v.caption);
  const title=element('strong','',v.caption),resize=element('div','chart-resize');
  title.title=v.caption;grip.title='Drag to move';
  grip.onpointerdown=resize.onpointerdown=e=>pictureDrag(e,el,index,true);
  const edit=()=>slicePanel(timeline,index);
  grip.ondblclick=e=>{if(!e.target.closest('button'))attempt(edit)};
  function apply(items,range,selector){
    change(()=>setSliceSelection(cache,items,range));
    const frame=$('charts').querySelector('[data-slicer="'+index+'"]');
    (frame?.querySelector(selector)||frame)?.focus({preventScroll:true});
  }
  const multi=button('Multi-select','ListChecks',()=>{
    ui.multi=!ui.multi;multi.setAttribute('aria-pressed',String(ui.multi));
  });
  multi.setAttribute('aria-pressed',String(!!ui.multi));
  const clear=button('Clear filter','ListFilter',()=>{ui.query='';ui.from=ui.anchor=null;apply([],null,'.slice-search')});
  grip.append(title,...timeline?[]:[multi],clear,button('Filter settings','Settings2',edit));
  el.append(grip,resize);
  try{
    const state=sliceItems(cache);
    clear.disabled=!state.active;clear.classList.toggle('active',state.active);
    (timeline?sliceTimeline:sliceButtons)(el,v,cache,state,ui,apply,paper);
  }catch(error){el.append(element('small','slice-error',error.message))}
  el.onkeydown=e=>{
    if(e.key==='Escape'){e.preventDefault();e.stopPropagation();focusGrid();return}
    if(e.target.closest('input,select'))return;
    if(cmdKey(e)){
      if(/^([yz])$/i.test(e.key)){
        e.preventDefault();e.stopPropagation();
        const back=e.key.toLowerCase()==='z'&&!e.shiftKey;
        historyStep(back?undo:redo,back?redo:undo);
        focusGrid();
      }
      return;
    }
    const step={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]}[e.key];
    if(e.target!==el){
      if(!step||!e.target.matches('.slice-option,.time-step'))return;
      const list=[...e.target.parentNode.querySelectorAll('button')],i=list.indexOf(e.target);
      e.preventDefault();e.stopPropagation();
      const item=list[i+step[0]+step[1]*v.columns];
      item?.focus();
      if(item&&e.shiftKey)item.dispatchEvent(new MouseEvent('click',{shiftKey:true}));
      return;
    }
    if(!step&&!['Enter','Delete','Backspace'].includes(e.key))return;
    e.preventDefault();e.stopPropagation();
    if(step)attempt(()=>moveSlicer(index,{x:Math.max(0,Math.min(maxCols-1,v.x+step[0])),y:Math.max(0,Math.min(maxRows-1,v.y+step[1]))}));
    else if(e.key==='Enter')attempt(edit);
    else attempt(()=>removeSlicer(index));
  };
  return el;
}
