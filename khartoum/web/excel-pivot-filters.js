"use strict";
function readPivotFilters(root,fields,cache){
  const out=[];
  for(const [i,node] of fields.entries()){
    const items=childrenNamed(child(node,'items'),'item').filter(n=>n.hasAttribute('x'));
    const hidden=item=>['1','true'].includes(attr(item,'h'));
    if(!items.some(hidden))continue;
    const col=cache.fields[i],list=child(col?.group,'groupItems')||col?.shared;
    if(!list)continue;
    const selected=items.filter(n=>!hidden(n)).map(n=>{
      const j=+attr(n,'x');
      const item=excelPivotKey(list.children[j],cache.date1904);
      if(col.group&&child(col.group,'groupItems'))item.groupId=j-1;
      return item;
    });
    if(selected.length)out.push({field:col.field,items:selected});
  }
  for(const n of childrenNamed(child(root,'filters'),'filter')){
    const type=attr(n,'type'),field=cache.fields[+attr(n,'fld')]?.field;
    if(!field||!pivotFilterTypes.some(([key])=>key===type))continue;
    const item={field,type};
    if(type.startsWith('caption')){
      item.first=readExcelString(attr(n,'stringValue1'));
      if(type.endsWith('Between'))item.second=readExcelString(attr(n,'stringValue2'));
    }else{
      item.measure=+attr(n,'iMeasureFld');
      if(pivotTop(type)){
        const top=firstTag(n,'top10');
        item.first=+attr(top,'val');item.bottom=['false','0'].includes(attr(top,'top'));
      }else{
        const tests=descendants(n,'customFilter');
        if(!tests.length)continue;
        item.first=+attr(tests[0],'val');
        if(tests[1])item.second=+attr(tests[1],'val');
      }
    }
    out.push(item);
  }
  return out;
}
// Pivot items selected by a slicer are also saved with h="1" on the field.
// Keeping that as a separate manual filter would make Clear ineffective.
function separatePivotFilters(next){
  for(const cache of next.slicerCaches||[])for(const report of cache.reports||[]){
    const {view}=sliceReport(report,next);
    if(!view.fieldFilters)continue;
    const include=cache.items?.length&&new Set(cache.items.map(i=>sliceKey(i.value)));
    view.fieldFilters=view.fieldFilters.filter(f=>{
      if(!f.items||sliceKey(f.field)!==sliceKey(cache.field))return true;
      if(cache.range)return !f.items.every(v=>v.numeric&&+v.value>=cache.range[0]&&+v.value<cache.range[1]);
      return !include||include.size!==f.items.length||!f.items.every(i=>include.has(sliceKey(i.value)));
    });
    if(!view.fieldFilters.length)delete view.fieldFilters;
  }
}
function writePivotFilters(root,view,index){
  const list=(view.fieldFilters||[]).filter(f=>!f.items);
  if(!list.length)return;
  const holder=xmlChild(root,'filters',{count:list.length});
  for(const [i,f] of list.entries()){
    const label=f.type.startsWith('caption'),test=f.type.slice(label?7:5);
    const node=xmlChild(holder,'filter',{fld:index(f.field),type:f.type,id:i+1,evalOrder:-1,
      iMeasureFld:label?null:f.measure,stringValue1:label?escapeExcelText(f.first):null,
      stringValue2:label&&f.second!=null?escapeExcelText(f.second):null});
    const col=xmlChild(xmlChild(node,'autoFilter',{ref:'A1'}),'filterColumn',{colId:0});
    if(pivotTop(f.type)){
      xmlChild(col,'top10',{top:f.bottom?0:1,percent:+(f.type==='percent'),val:f.first});
      continue;
    }
    const band=test.endsWith('Between'),outside=test==='NotBetween';
    const group=xmlChild(col,'customFilters',{and:band?+!outside:null});
    const emit=(operator,val)=>xmlChild(group,'customFilter',{operator,val});
    const text=v=>label?escapeExcelText(v).replace(/[~?*]/g,'~$&'):v;
    const a=text(f.first);
    if(band){
      emit(outside?'lessThan':'greaterThanOrEqual',a);
      emit(outside?'greaterThan':'lessThanOrEqual',text(f.second));
    }else if(/Contains|BeginsWith|EndsWith/.test(test)){
      emit(test.startsWith('Not')?'notEqual':'equal',
        (test.endsWith('BeginsWith')?'':'*')+a+(test.endsWith('EndsWith')?'':'*'));
    }else emit(test[0].toLowerCase()+test.slice(1),a);
  }
}
