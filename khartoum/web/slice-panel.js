"use strict";
const timelineLevels=['Years','Quarters','Months','Days'];
const reportRef=({sheet,name})=>({sheet,name});
function slicePanel(timeline,index){
  const s=current(),existing=s.slicers?.[index],prior=existing&&sliceCache(existing);
  const all=sliceReports(),sources=all.map(({view,sheet,name})=>({
    view,label:'PivotTable · '+sheet+' / '+name,match:!!prior?.reports?.some(r=>sliceTarget(r,{sheet,name}))||view===pivotAt()
  }));
  if(!timeline)for(const tab of book.sheets)for(const table of tab.tables||[])
    sources.push({table,label:'Table · '+tab.name+' / '+table.name,match:table.name===(prior?prior.table:tableAt()?.name)});
  if(!sources.length)throw Error('First create '+(timeline?'a PivotTable with a date column.':'a table or PivotTable.'));
  const title=timeline?'timeline':'slicer';
  const p=panel((existing?'Edit ':'Insert ')+title,existing?'Apply':'Insert',submit);
  p.dialog.classList.add('slice-panel');
  const src=selectInput('Source',sources.map((t,i)=>[i,t.label]),Math.max(0,sources.findIndex(t=>t.match)));
  const field=selectInput('Field',[]),caption=textInput('Caption',existing?.caption||'');
  const anchor=textInput('Anchor cell',ref(existing?.x??a.x,existing?.y??a.y));
  const columns=textInput('Button columns',existing?.columns||1,'number');
  columns.min=1;columns.max=20;
  const level=selectInput('Time level',timelineLevels.map((n,i)=>[i,n]),existing?.level??2);
  const order=selectInput('Sort',['Ascending','Descending'],prior?.descending?'Descending':'Ascending');
  const targets=element('div','slice-targets'),list=labelled('Report connections',[targets]);
  const message=element('small','slice-preview');
  let connections=[];
  const reportIds=()=>connections.filter(o=>o.el.checked).map(c=>reportRef(c.report));
  const spec=()=>{
    const choice=sources[src.value],base={field:field.value};
    if(choice.table)return {...base,table:choice.table.name};
    const reports=reportIds();
    if(!reports.length)throw Error('Select at least one report connection.');
    // A grouped field can be shared only by reports that interpret its
    // keys the same way. A raw date and a month may have the same name.
    const binding=view=>{
      const g=view.groups?.find(g=>sliceKey(g.name)===sliceKey(field.value));
      return g?JSON.stringify([g.field,g.unit,g.step,g.start,g.end,g.labels]):'';
    };
    const key=binding(choice.view);
    if(reports.some(t=>binding(sliceReport(t).view)!==key))
      throw Error('Connect reports that use the same groups for this field.');
    return {...base,reports,timeline};
  };
  function preview(){
    try{
      const {items,lo,hi}=sliceItems(spec());
      if(timeline&&!Number.isFinite(lo))throw Error('Choose a column containing worksheet dates.');
      message.textContent=timeline?timelineDate(lo)+' – '+timelineDate(hi):
        items.length+' distinct items · '+items.slice(0,4).map(i=>i.label).join(', ')+(items.length>4?' …':'');
      p.ok.disabled=false;
    }catch(error){message.textContent=error.message;p.ok.disabled=true}
  }
  function choose(){
    const {table,view}=sources[src.value];
    list.hidden=!!table;targets.replaceChildren();connections=[];
    if(!table){
      const key=pivotSourceKey(view.source);
      for(const report of all){
        if(pivotSourceKey(report.view.source)!==key)continue;
        const selected=prior?prior.reports.some(t=>sliceTarget(t,report)):report.view===view;
        const {row,el}=checkBox(report.sheet+' / '+report.name,selected);
        el.onchange=preview;
        targets.append(row);connections.push({report,el});
      }
    }
    const names=table?table.columns.map(c=>c.name):pivotSource(view).headings.slice();
    if(!table&&!timeline)for(const g of view.groups||[])
      if(!names.some(n=>sliceKey(n)===sliceKey(g.name)))names.push(g.name);
    field.replaceChildren();
    for(const n of names)field.add(new Option(n,n));
    if(prior)field.value=prior.field;
    else if(table===tableAt()&&table)field.selectedIndex=a.x-table.range[0];
    if(!existing)caption.value=field.value;
    preview();
  }
  function submit(){
    const config=spec(),[x,y,r,d]=rangeOf(anchor.value);
    if(x!==r||y!==d)throw Error('Choose a single anchor cell.');
    const state=sliceItems(config),title=caption.value.trim()||config.field;
    if(!validColumnName(title))throw Error('Choose a caption up to 255 characters long.');
    if(timeline&&!Number.isFinite(state.lo))throw Error('Choose a column containing dates.');
    const overlap=(book.slicerCaches||[]).find(c=>c!==prior&&c.field===config.field&&!!c.timeline===timeline&&
      (config.table?config.table===c.table:c.reports?.some(r=>config.reports.some(t=>sliceTarget(r,t)))));
    if(overlap&&(!config.table&&(config.reports.length!==overlap.reports.length||
      !config.reports.every(t=>overlap.reports.some(r=>sliceTarget(r,t))))||prior))
      throw Error('Edit the existing '+(timeline?'timeline':'slicer')+' to change its report connections.');
    const taken=new Set((book.slicerCaches||[]).map(c=>sliceKey(c.name)));
    const cache=prior||overlap||{name:newTableName(timeline?'Timeline_':'Slicer_',taken)};
    const controls=new Set(book.sheets.flatMap(tab=>(tab.slicers||[]).map(v=>sliceKey(v.name))));
    const view=existing||{name:uniqueColumnName(title,0,controls),cache:cache.name,
      width:timeline?456:228,height:timeline?144:Math.max(136,Math.min(320,77+Math.ceil(state.items.length/+columns.value)*31))};
    const refresh=prior?.items||prior?.range?[...prior.reports,...config.reports]:null;
    change(()=>{
      if(!existing){
        (s.slicers??=[]).push(view);
        if(!overlap)(book.slicerCaches??=[]).push(cache);
      }
      Object.assign(cache,config,{descending:order.value==='Descending'});
      if(x!==view.x||y!==view.y)Object.assign(view,{dx:0,dy:0});
      Object.assign(view,{caption:title,x,y,columns:+columns.value,level:+level.value});
      validateSlicers(book);
      if(refresh)refreshSliceReports(refresh);
    },!refresh);
    revealCell(x,y);
  }
  if(existing){
    src.disabled=true;field.disabled=true;
    p.footer.prepend(action('Remove',()=>{removeSlicer(index);p.dialog.close()}));
  }
  src.onchange=()=>attempt(choose);
  field.onchange=()=>{caption.value=field.value;preview()};
  p.content.append(labelled('Source',[src]),group(labelled('Field',[field]),labelled('Caption',[caption])),message,
    group(labelled('Anchor cell',[anchor]),timeline?labelled('Time level',[level]):labelled('Button columns',[columns]),
      ...timeline?[]:[labelled('Sort',[order])]),list);
  choose();p.open(existing?caption:field);
}
function removeSlicer(index){
  const tab=current(),v=tab.slicers[index],cache=sliceCache(v);
  change(()=>{
    tab.slicers.splice(index,1);
    if(!book.sheets.some(s=>s.slicers?.some(item=>item.cache===v.cache)))setSliceSelection(cache);
  });
}
function moveSlicer(index,patch){
  change(()=>{
    Object.assign(current().slicers[index],patch);
    validateSlicers(book);
  },true);
  $('charts').querySelector('[data-slicer="'+index+'"]')?.focus({preventScroll:true});
}
