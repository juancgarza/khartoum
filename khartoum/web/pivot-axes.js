"use strict";
// Field order belongs to a PivotTable, not its shared cache. For value
// sorts, compare each sibling's underlying aggregate in its parent context.
const pivotByRow=view=>view.values.length>1&&view.rows.some(e=>e.measure>0);
const pivotFoldKey=item=>JSON.stringify([item.field,pivotMemberKey(item)]);
function pivotOrderTree(root,source,fields,layout){
  const sorts=layout?.spec.sorts||[];
  if(!sorts.length)return;
  const byField=new Map(sorts.map(s=>[s.field,s])),targets=[],requests=[];
  const basis={...source,literalLabels:true};
  function visit(group,parents){
    const sort=byField.get(fields[parents.length]);
    const m=sort?.measure==null?null:{...layout.spec.values[sort.measure],show:'normal'};
    for(const entry of group.values()){
      const items=[...parents,entry.item];
      if(m){
        if(requests.length>=10000||requests.length*(source.range[3]-source.range[1])>=30000000)
          throw Error('Choose fewer groups to sort by value.');
        const formula=pivotFormula(basis,layout.spec,m,{items},{items:[]},0,1,layout.slices).slice(1);
        if(formula.length>8191)throw Error('Choose fewer items when sorting by value.');
        requests.push({i:source.i,x:0,y:0,formula});targets.push(entry);
      }
      if(entry.children.size)visit(entry.children,items);
    }
  }
  visit(root,[]);
  if(requests.length){
    const results=model.probe(requests);
    for(const [i,entry] of targets.entries())entry.amount=results[i][0]?.type===1?+results[i][0].text:null;
  }
  const collator=new Intl.Collator('en',{numeric:true,sensitivity:'base'});
  return (a,b)=>{
    const sort=byField.get(a.item.field);
    if(!sort)return (a.item.groupId||0)-(b.item.groupId||0);
    const k=sort.order==='ascending'?1:-1;
    if(sort.measure!=null){
      if(a.amount==null||b.amount==null)return Number(a.amount==null)-Number(b.amount==null);
      return k*(a.amount-b.amount);
    }
    if(!a.item.value||!b.item.value)return Number(!a.item.value)-Number(!b.item.value);
    if(a.item.groupId!=null)return k*(a.item.groupId-b.item.groupId);
    if(a.item.numeric&&b.item.numeric)return k*(+a.item.value- +b.item.value);
    return k*collator.compare(a.item.label,b.item.label);
  };
}
// The virtual Values field can occur between two real dimensions. Transpose
// the inner loop only within a common prefix, preserving parent totals.
function pivotMeasures(entries,position,values){
  const out=[];
  for(let i=0;i<entries.length;){
    let end=i+1;
    while(end<entries.length&&entries[i].items.length>=position&&entries[end].items.length>=position&&
      entries[i].items.slice(0,position).every((key,j)=>key===entries[end].items[j]))end++;
    for(let m=1;m<=values.length;m++)for(let k=i;k<end;k++)out.push({...entries[k],measure:m});
    i=end;
  }
  return out;
}
function pivotAxisSlot(level,place){
  return level+Number(place!=null&&level>=place);
}
function pivotLabelHit(view,x,y){
  if(!view||view.filterOnly||view.live||!view.managed)return;
  const row=x<view.first[0]&&y>=view.first[1],column=y<view.first[1]&&x>=view.first[0];
  if(!row&&!column)return;
  const fields=row?view.rowFields:view.colFields;
  if(fields.length<2)return;
  const entry=row?view.rows[y-view.first[1]]:view.cols[x-view.first[0]];
  if(!entry||entry.measure===-1&&!entry.header||entry.bottom)return;
  const place=entry.measure>0||row&&entry.header&&pivotByRow(view)?view.measurePosition??fields.length:null;
  const offset=row?x-view.range[0]:y-view.first[1]+fields.length+Number(place!=null);
  if(place!=null&&offset===place&&!(row&&view.reportLayout==='compact'))return;
  const j=row&&view.reportLayout==='compact'?entry.items.length-1:offset-Number(place!=null&&offset>place);
  if(row&&!pivotLabelVisible(view,entry,y-view.first[1],j,place))return;
  const item=entry.items[j];
  if(!item||j===fields.length-1)return;
  const folded=view.collapsed?.some(k=>k.field===item.field&&pivotMemberKey(k)===pivotMemberKey(item))||false;
  return {view,item,folded};
}
function togglePivotItem({view,item,folded},entire=false){
  requireUnprotected(current());
  const options=pivotOptions(view);
  const old=options.collapsed.filter(k=>k.field!==item.field||!entire&&pivotMemberKey(k)!==pivotMemberKey(item));
  if(!folded){
    if(entire){
      const source=pivotSource(view);
      const entries=pivotDimensions(source,[item.field],pivotSourceRows(source,[]),false,false);
      if(entries.length>10000)throw Error('Use fewer items to collapse this field.');
      for(const {items} of entries)if(items.length)old.push({field:item.field,value:items[0].value});
    }else old.push({field:item.field,value:item.value});
  }
  options.collapsed=old;
  const layout=buildPivotLayout(options,view);
  putPivot(layout,view);
}
function paintPivotLabel(td,span,x,y){
  const hit=pivotLabelHit(pivotAt(x,y),x,y);
  if(!hit)return;
  span.classList.add(hit.folded?'pivot-folded':'pivot-open');
  td.title+='\nDouble-click to '+(hit.folded?'expand':'collapse')+' this item';
}
function validatePivotLayout(v){
  checkReportOptions(v);
  const names=[...v.rowFields,...v.colFields];
  if(v.subtotalTop!=null&&typeof v.subtotalTop!=='boolean'||v.subtotals!=null&&typeof v.subtotals!=='boolean'||
    v.sorts!=null&&(!Array.isArray(v.sorts)||v.sorts.length>names.length||
      v.sorts.some(s=>!names.includes(s?.field)||!['ascending','descending'].includes(s.order)||
        s.measure!=null&&(!Number.isInteger(s.measure)||!v.values[s.measure])))||
    v.collapsed!=null&&(!Array.isArray(v.collapsed)||v.collapsed.length>100000||
      v.collapsed.some(k=>!names.includes(k?.field)||typeof k.value!=='string'||k.value.length>65534)))
    throw Error('Check the PivotTable layout.');
}
