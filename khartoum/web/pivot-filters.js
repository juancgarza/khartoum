"use strict";
// A report filter selects one page. Manual field selection and value filters
// work on axis items. Resolve those against the source before making the
// visible hierarchy so subtotals, grand totals and drill-down agree.
const pivotComparisons=[
  ['Equal','Equals'],['NotEqual','Does not equal'],['GreaterThan','Greater than'],
  ['GreaterThanOrEqual','At least'],['LessThan','Less than'],['LessThanOrEqual','At most'],
  ['Between','Between'],['NotBetween','Outside']
];
const pivotLabelTests=[['BeginsWith','Starts with'],['NotBeginsWith','Does not start with'],
  ['EndsWith','Ends with'],['NotEndsWith','Does not end with'],['Contains','Contains'],['NotContains','Does not contain']];
const pivotFilterTypes=[...pivotComparisons.map(([id,label])=>['value'+id,'Value · '+label]),
  ['count','Top / bottom items'],['percent','Top / bottom percent'],['sum','Top / bottom sum'],
  ...[...pivotLabelTests,...pivotComparisons].map(([id,label])=>['caption'+id,'Label · '+label])];
const pivotTop=type=>['count','percent','sum'].includes(type);
function checkPivotFilters(filters,values){
  if(filters==null)return;
  if(!Array.isArray(filters)||filters.length>128)throw Error('Use at most 128 PivotTable field filters.');
  const error=()=>Error('Check the field and comparison in the pivot filter.');
  for(const f of filters){
    if(!f||typeof f.field!=='string'||!f.field||f.field.length>32767)throw error();
    if(f.items){
      if(!Array.isArray(f.items)||!f.items.length||f.items.length>10000||!f.items.every(i=>i&&
        typeof i.value==='string'&&i.value.length<=32767&&(!i.numeric||numeric(i.value))&&
        (!i.logical||/^(TRUE|FALSE)$/.test(i.value))))throw error();
      continue;
    }
    if(!pivotFilterTypes.some(([type])=>f.type===type))throw error();
    const tests=[f.first,...(f.type.endsWith('Between')?[f.second]:[])];
    if(f.type.startsWith('caption')){
      if(!tests.every(t=>typeof t==='string'&&t.length<=255))throw error();
    }else{
      if(!Number.isInteger(f.measure)||!values[f.measure]||!tests.every(Number.isFinite))throw error();
      if(pivotTop(f.type)&&(!(f.first>0)||f.type==='count'&&!Number.isInteger(f.first)||f.type==='percent'&&f.first>100))
        throw Error('Use a positive count, sum, or percentage up to 100.');
    }
  }
}
function pivotCompare(test,actual){
  const text=test.type.startsWith('caption');
  const key=v=>text?String(v).toUpperCase():v;
  const a=key(actual),b=key(test.first),c=key(test.second);
  const rule=test.type.slice(text?7:5);
  if(rule==='GreaterThan')return a>b;
  if(rule==='GreaterThanOrEqual')return a>=b;
  if(rule==='LessThan')return a<b;
  if(rule==='LessThanOrEqual')return a<=b;
  const op=rule.replace(/^Not/,'');
  const yes=op==='Equal'?a===b:op==='Between'?(a>=b&&a<=c||a>=c&&a<=b):
    op==='BeginsWith'?a.startsWith(b):op==='EndsWith'?a.endsWith(b):a.includes(b);
  return yes!==rule.startsWith('Not');
}
function pivotTopItems(test,values){
  const sorted=values.slice().sort((a,b)=>test.bottom?a.value-b.value:b.value-a.value);
  if(!sorted.length)return [];
  let n=test.first;
  if(test.type!=='count'){
    const amount=test.type==='sum'?test.first:sorted.reduce((t,k)=>t+k.value,0)*test.first/100;
    let sum=0;n=0;
    do{sum+=sorted[n++].value}while(n<sorted.length&&sum<amount);
  }
  while(n<sorted.length&&sorted[n].value===sorted[n-1].value)n++;
  return sorted.slice(0,n).map(v=>v.item);
}
function pivotActiveFilters(source,spec,prior){
  const filters=spec.fieldFilters||[];
  checkPivotFilters(filters,spec.values);
  const active=sliceReportFilters(prior);
  for(const f of filters)if(f.items)active.push(f);
  for(const f of filters){
    if(f.items)continue;
    const ids=pivotSourceRows(source,spec.pages,active);
    const options=pivotDimensions(source,[f.field],ids,false,false).flatMap(g=>g.items);
    let selected;
    if(f.type.startsWith('caption'))selected=options.filter(item=>pivotCompare(f,item.label));
    else{
      if(options.length>10000||options.length*source.range[3]>30000000)throw Error('Choose fewer items for this value filter.');
      // Ask Blood to aggregate each item. A value filter always compares
      // the underlying measure, even when the display uses a percentage.
      const m={...spec.values[f.measure],show:'normal'};
      const view={range:[0,0],first:[0,1],pages:spec.pages,values:[m],colFields:[]};
      const basis={...source,literalLabels:true};
      const results=model.probe(options.map(item=>{
        const formula=pivotFormula(basis,view,m,{items:[item]},{items:[]},0,1,active).slice(1);
        if(formula.length>8191)throw Error('Choose fewer items in this report filter.');
        return {i:source.i,x:0,y:0,formula};
      }));
      const values=[];
      for(const [j,output] of results.entries()){
        if(output[0]?.type===1)values.push({item:options[j],value:+output[0].text});
      }
      selected=pivotTop(f.type)?pivotTopItems(f,values):values.filter(v=>pivotCompare(f,v.value)).map(v=>v.item);
    }
    if(!selected.length)throw Error('No items matched the filter on '+f.field+'.');
    if(selected.length!==options.length)active.push({field:f.field,items:selected});
  }
  return active;
}
function pivotFilterSource(view){
  const source=pivotSource(view);
  source.calculated=calculatedFields(source.headings,view.calculated);
  return {source,slices:pivotActiveFilters(source,view,view)};
}
