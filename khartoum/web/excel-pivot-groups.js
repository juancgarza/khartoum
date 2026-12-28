"use strict";
function readPivotGroups(fields,date1904=false){
  const groups=[];
  for(const [i,f] of fields.entries()){
    const range=child(f.group,'rangePr');
    if(!range)continue;
    const unit=attr(range,'groupBy')||'range';
    const base=f.group.hasAttribute('base')?+attr(f.group,'base'):i;
    const field=fields[base]?.field;
    const labels=Array.from(child(f.group,'groupItems')?.children||[],v=>readExcelString(attr(v,'v')));
    const step=Number(attr(range,'groupInterval')||1);
    const g={unit,name:f.field,field,step,labels};
    for(const edge of ['start','end']){
      const date=attr(range,edge+'Date');
      const num=attr(range,edge+'Num');
      const key=edge==='start'?'autoStart':'autoEnd';
      if(!range.hasAttribute(key)||flag(range,key))continue;
      if(unit==='range'&&num)g[edge]=Number(num);
      if(unit!=='range'&&date)g[edge]=excelDate(date.slice(0,10),date1904);
    }
    try{checkPivotGroups([g]);groups.push(g)}catch{}
  }
  return groups;
}
function pivotSourceKey(source){
  return JSON.stringify([source.sheet,source.table||source.range]);
}
// Reports sharing the same fact range share the original cache fields.
// Derived date/number levels extend the cache, not its source records.
function buildPivotGroups(cache,source){
  const key=pivotSourceKey(source);
  for(const views of model.pivots||[])for(const view of views){
    if(!view.groups?.length||pivotSourceKey(view.source)!==key)continue;
    for(const g of view.groups){
      const base=cache.lookup.get(g.field.toUpperCase()),name=g.name.toUpperCase();
      const current=cache.columns[base],original=current?.database||current;
      const inPlace=base!=null&&cache.lookup.get(name)===base;
      if(!original||original.group||inPlace&&current.group||!inPlace&&cache.lookup.has(name))continue;
      let lo=Infinity,hi=-Infinity;
      for(const item of original.items){
        if(item.type!=='n'&&item.type!=='d')continue;
        lo=Math.min(lo,+item.value);hi=Math.max(hi,+item.value);
      }
      let bounds;
      try{bounds=groupBounds(g,lo,hi)}catch{continue}
      const column={field:g.name,items:[],ids:new Map(),lookup:new Map(),group:{g,bounds,base}};
      for(let j=-1;j<=bounds.n;j++){
        const value=pivotGroupLabel(g,bounds,j);
        storePivotKey(column,{type:'s',value,v:escapeExcelText(value)});
      }
      // Excel often groups the database date field itself into months.
      // Its records still index the original dates. The group's own items
      // are a second dictionary used by the PivotTable and its slicers.
      if(inPlace){
        column.database=original;
        column.parent=current.parent;
        cache.columns[base]=column;
        continue;
      }
      let parent=current;
      while(parent.parent!=null)parent=cache.columns[parent.parent];
      parent.parent=cache.columns.length;cache.lookup.set(name,cache.columns.length);
      cache.columns.push(column);
    }
  }
}
function writePivotGroup(node,column){
  if(!column.group&&column.parent==null)return;
  const holder=xmlChild(node,'fieldGroup',{par:column.parent,base:column.group?.base});
  if(!column.group)return;
  const {g,bounds}=column.group;
  const {start,end}=bounds;
  const opts=g.unit==='range'?{startNum:start,endNum:end}:
    {startDate:groupDate(start)+'T00:00:00',endDate:groupDate(end)+'T00:00:00'};
  xmlChild(holder,'rangePr',{groupBy:g.unit,groupInterval:g.step===1?null:g.step,
    autoStart:g.start==null?null:0,autoEnd:g.end==null?null:0,...opts});
  const group=xmlChild(holder,'groupItems',{count:column.items.length});
  for(const item of column.items)xmlChild(group,item.type,{v:item.v});
}
