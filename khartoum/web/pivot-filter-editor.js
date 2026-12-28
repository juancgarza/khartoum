"use strict";
function pivotFilterLabel(f,values){
  if(f.items)return f.field+' · '+f.items.length+' selected';
  const band=f.type.endsWith('Between');
  const label=pivotTop(f.type)?(f.bottom?'Bottom ':'Top ')+f.first+(f.type==='percent'?'%':f.type==='sum'?' by sum':''):
    pivotFilterTypes.find(([type])=>type===f.type)[1].split(' · ')[1]+' '+f.first+(band?' and '+f.second:'');
  return f.field+' · '+(f.measure!=null?(values[f.measure]?.caption||'Value')+' · ':'')+label;
}
function pivotFilterEditor(source,spec,edit,save){
  const {fieldFilters:filters,values}=spec;
  const current=filters[edit],names=[...new Set([current?.field,...spec.rowFields,...spec.colFields].filter(Boolean))];
  if(!names.length)throw Error('Add a row or column to filter its items.');
  const field=selectInput('Filter items in',names,current?.field);
  const rule=selectInput('Condition',[['items','Select items'],...pivotFilterTypes],current?.type||'items');
  const by=selectInput('Based on',values.map((v,i)=>[i,v.caption]),current?.measure??0);
  const direction=selectInput('Order',[['top','Top'],['bottom','Bottom']],current?.bottom?'bottom':'top');
  const first=textInput('Filter value',String(current?.first??'')),second=textInput('Second value',String(current?.second??''));
  const find=textInput('Search items'),list=element('div','pivot-item-list'),count=element('small');
  const selected=new Set(),limit=80;
  let items=[],filtered=[],page=0;
  const ui=panel('PivotTable filter','Apply',()=>{
    const f={field:field.value};
    if(rule.value==='items'){
      if(!selected.size)throw Error('Select at least one item.');
      f.items=items.filter(i=>selected.has(i)).map(({value,numeric,logical,groupId})=>({value,numeric,logical,groupId}));
    }else{
      f.type=rule.value;
      const caption=f.type.startsWith('caption');
      if(!first.value.length)throw Error('Enter a value to compare.');
      f.first=caption?first.value:Number(first.value);
      if(f.type.endsWith('Between')){
        if(!second.value.length)throw Error('Enter both bounds.');
        f.second=caption?second.value:Number(second.value);
      }
      if(!caption)f.measure=+by.value;
      if(pivotTop(f.type))f.bottom=direction.value==='bottom';
    }
    const next=filters.filter((item,j)=>j!==edit&&(item.field!==f.field||!!item.items!==!!f.items));
    if(!f.items||f.items.length!==items.length)next.push(f);
    checkPivotFilters(next,values);
    // Check the complete result, including existing filters, before closing.
    buildPivotLayout({...spec,fieldFilters:next});
    save(next);
  });
  ui.dialog.classList.add('pivot-filter-panel');
  const prev=action('Previous',()=>{page--;render()}),next=action('Next',()=>{page++;render()});
  const reset=(add,only=false)=>{
    if(only)selected.clear();
    for(const item of filtered)add?selected.add(item):selected.delete(item);
    render();
  };
  function status(){count.textContent=selected.size+' of '+items.length+' selected · '+filtered.length+' shown'}
  function render(){
    list.replaceChildren();prev.disabled=page<=0;next.disabled=(page+1)*limit>=filtered.length;
    for(const item of filtered.slice(page*limit,(page+1)*limit)){
      const check=checkBox(item.label,selected.has(item));
      check.el.onchange=()=>{if(check.el.checked)selected.add(item);else selected.delete(item);status()};
      list.append(check.row);
    }
    status();
  }
  function search(){
    const text=find.value.toUpperCase();
    filtered=items.filter(item=>item.label.toUpperCase().includes(text));
    page=0;render();
  }
  function fill(){
    const prior=current?.field===field.value?current:filters.find(f=>f.field===field.value&&f.items);
    const group=groupSource(pivotSource({source:spec.source}),spec.groups);
    const old=new Set(prior?.items?.map(v=>sliceKey(v.value)));
    const rows=pivotSourceRows(group,[]);
    items=pivotDimensions(group,[field.value],rows,false,false).map(a=>a.items[0]);
    selected.clear();
    for(const item of items)if(!old.size||old.has(sliceKey(item.value)))selected.add(item);
    find.value='';search();
  }
  const manual=element('div','pivot-manual'),condition=element('div','pivot-condition');
  manual.append(find,group(action('Select all',()=>reset(true)),action('None',()=>reset(false)),
    action('Only matches',()=>reset(true,true))),list,group(count,flexSpace(),prev,next));
  find.oninput=search;
  const metric=labelled('Based on',[by]),order=labelled('Order',[direction]);
  const bounds=group(first,second);
  condition.append(group(metric,order),bounds,element('small','','Filters use each item’s total. Refresh the report to include new groups and reapply the filter.'));
  function update(){
    manual.hidden=rule.value!=='items';condition.hidden=!manual.hidden;
    metric.hidden=rule.value.startsWith('caption');order.hidden=!pivotTop(rule.value);
    second.hidden=!rule.value.endsWith('Between');
    if(!order.hidden&&!first.value)first.value='10';
    if(!manual.hidden)fill();
  }
  field.onchange=rule.onchange=()=>{try{ui.message.textContent='';update()}catch(e){ui.message.textContent=e.message}};
  ui.content.append(group(labelled('Field',[field]),labelled('Condition',[rule])),manual,condition);
  if(current)ui.footer.prepend(action('Clear filter',()=>{save(filters.filter(f=>f!==current));ui.dialog.close()},'outline'));
  update();ui.open(field);
}
