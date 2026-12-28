"use strict";
// A value field can occur more than once. The Values button represents the
// position of *all* measures on an axis and has no source column of its own.
const pivotZones=[
  ['pageFields','Filters','Filter'],['colFields','Columns','Columns3'],
  ['rowFields','Rows','Rows3'],['values','Values','Sigma']
];
function pivotAreas(spec){
  const areas={};
  for(const [zone] of pivotZones){
    areas[zone]=spec[zone].map((v,index)=>({zone,index,field:zone==='values'?v.field:v,measure:zone==='values'?v:null}));
  }
  if(spec.values.length>1){
    const zone=spec.byRow?'rowFields':'colFields',list=areas[zone];
    const at=Math.min(spec.measurePosition??list.length,list.length);
    list.splice(at,0,{zone,axis:true});
  }
  return areas;
}
function pivotFieldKind(source,field){
  const x=source.field(field),[,t,,d]=source.range;
  let number=false,date=false;
  for(let y=t+1;y<=d;y++){
    const c=source.cell(x,y);
    if(!c?.text)continue;
    if(c.type!==1)return 'text';
    if(!number){
      const fmt=decimalFormat(sheetCellStyle(source.s,x,y));
      date=!!fmt&&Codec.SSF.is_date(fmt);
    }
    number=true;
  }
  return date?'date':number?'number':'text';
}
function pivotValueName(values,field,aggregate,except){
  const used=new Set(values.filter(v=>v!==except).map(v=>v.caption.toUpperCase()));
  const base=pivotValue(field,aggregate).caption;
  let next=base,n=2;
  while(used.has(next.toUpperCase()))next=base+' '+n++;
  return next;
}
function pivotMoveField(spec,item,dest,at,kind){
  const slots=pivotAreas(spec);
  const {zone,field,axis}=item;
  const measure=zone==='values'?spec.values[item.index]:null;
  const dimension=dest==='rowFields'||dest==='colFields';
  const group=spec.groups.some(g=>g.name===field);
  const calculated=spec.calculated.some(c=>c.name===field);
  if(axis&&!dimension)throw Error('Move the Values button to Rows or Columns.');
  if(dest&&group&&!dimension)throw Error('A grouped field belongs in Rows or Columns.');
  if(dest&&calculated&&dest!=='values')throw Error('Put calculated fields in Values.');
  if(dest==='values'&&!measure&&spec.values.length>=16)throw Error('Use at most 16 values.');
  const removed=slot=>{
    if(axis||slot.axis)return axis&&slot.axis;
    if(!zone&&!dest)return slot.field===field;
    if(slot.measure)return slot.measure===measure;
    return slot.field===field&&(dest!=='values'||zone&&zone!=='values');
  };
  // Insertions use a gap in the original list, before taking out the
  // dragged item. This also makes moving to the end of the same list work.
  const gap=dest?slots[dest].slice(0,at??slots[dest].length).filter(s=>!removed(s)).length:0;
  for(const [key] of pivotZones)slots[key]=slots[key].filter(s=>!removed(s));
  if(dest){
    const slot={field,axis};
    if(dest==='values'){
      const op=calculated||kind==='number'?'SUM':'COUNT';
      slot.measure=measure||pivotValue(field,op,pivotValueName(spec.values,field,op));
    }
    slots[dest].splice(gap,0,slot);
  }
  for(const key of ['rowFields','colFields','pageFields']){
    const names=slots[key].filter(s=>!s.axis).map(s=>s.field);
    if(names.length>8&&names.length>spec[key].length)throw Error('Use up to eight fields in this area.');
    spec[key]=names;
  }
  const old=spec.values;
  spec.values=slots.values.map(s=>s.measure);
  const names=[...spec.rowFields,...spec.colFields];
  const mapped=i=>spec.values.indexOf(old[i]);
  spec.pages=spec.pages.filter(p=>spec.pageFields.includes(p.field));
  spec.repeatFields=spec.repeatFields.filter(f=>spec.rowFields.includes(f));
  spec.collapsed=spec.collapsed.filter(c=>names.includes(c.field));
  spec.sorts=spec.sorts.filter(s=>names.includes(s.field)&&(s.measure==null||mapped(s.measure)>=0));
  for(const rule of [...spec.fieldFilters,...spec.sorts]){
    if(rule.measure==null)continue;
    rule.measure=mapped(rule.measure);
    if(rule.measure<0)throw Error('Clear the filter on this value before removing it.');
  }
  for(const v of spec.values)if(v.baseField&&pivotNeedsBase(v.show)&&!names.includes(v.baseField))
    throw Error('Change Show values as for '+v.caption+' before removing '+v.baseField+'.');
  spec.byRow=spec.values.length>1&&slots.rowFields.some(s=>s.axis);
  const index=slots[spec.byRow?'rowFields':'colFields'].findIndex(s=>s.axis);
  spec.measurePosition=spec.values.length>1&&index!==-1?index:undefined;
  return gap;
}

function pivotMeasureSettings(spec,index,save){
  const previous=spec.values[index];
  const op=selectInput('Summarize values by',pivotCalcs,previous.aggregate);
  op.disabled=spec.calculated.some(f=>f.name===previous.field);
  const show=selectInput('Show values as',pivotAs,previous.show||'normal');
  const settings=pivotComparisonEditor({show},'',spec.source,previous);
  const {caption,format,controls}=settings;
  const auto=()=>pivotValueName(spec.values,previous.field,op.value,previous);
  let suggested=auto();
  op.onchange=()=>{
    const old=suggested;suggested=auto();
    if(caption.value===old)caption.value=suggested;
  };
  const ui=panel('Value Field Settings','Apply',()=>{
    const label=caption.value.trim()||auto();
    if(spec.values.some(m=>m!==previous&&m.caption.toUpperCase()===label.toUpperCase()))
      throw Error('Give each value a different name.');
    save({...pivotValue(previous.field,op.value,label),show:show.value,...settings.read()});
  });
  const refresh=()=>settings.refresh(()=>spec);
  show.onchange=()=>{
    if(!format.value||format.value===pivotNumberFormat(previous.show))format.value='';
    refresh();
  };
  ui.content.append(element('small','','Source field · '+previous.field),
    labelled('Custom name',[caption]),labelled('Summarize values by',[op]),labelled('Show values as',[show]),
    controls.firstElementChild,labelled('Number format',[format]));
  // The comparison controls are now direct children of this dialog.
  ui.content.onchange=refresh;
  ui.dialog.classList.add('pivot-measure-settings');
  refresh();ui.open(caption);
}
function pivotPageChoice(spec,field,save){
  const list=pivotPageItems(spec,field),selected=spec.pages.find(v=>v.field===field);
  let j=selected?list.findIndex(i=>i.value===selected.value):-1;
  if(selected&&j<0){j=list.length;list.push(selected)}
  const select=selectInput('Report filter '+field,[['all','(All)'],...list.map((v,i)=>[i,v.label||v.value||'(blank)'])],j<0?'all':j);
  const ui=panel('Report filter','Apply',()=>save(select.value==='all'?null:list[+select.value]));
  ui.content.append(labelled(field,[select]));ui.open(select);
}
function pivotFieldMenu(anchor,options){
  popup(anchor,options);
  const buttons=Array.from(menu.children);
  for(const [i,b] of buttons.entries())b.onkeydown=e=>{
    const {key}=e;
    if(key==='Escape'||key==='Tab'){
      menu.hidden=true;anchor.focus();
    }else if(key==='ArrowDown'||key==='ArrowUp'||key==='Home'||key==='End'){
      const n=buttons.length;
      buttons[key==='Home'?0:key==='End'?n-1:(n+i+(key==='ArrowUp'?-1:1))%n].focus();
    }else return;
    e.preventDefault();e.stopPropagation();
  };
  buttons[0].focus();
}
