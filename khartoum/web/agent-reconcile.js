'use strict';
// Match only original worksheet fields. All grouping, money arithmetic
// and status classification live in Blood. Return coordinates by default.
const reconciliationStatuses=Object.freeze({
  matched:'Matched',left_only:'Left only',right_only:'Right only',difference:'Amount differs',
  duplicate:'Duplicate key',invalid_key:'Invalid key',invalid_amount:'Invalid amount'
});
const reconciliationFilters={exceptions:'Needs review',all:'All groups',...reconciliationStatuses};
function validateReconciliation(args){
  for(const s of [args.left,args.right]){
    agentRequire(!!s.table!==!!s.range,'Choose exactly one table or headed range on each side.');
    const fields=s.keys.map(v=>v.trim().normalize('NFC').toUpperCase());
    if(s.amount)fields.push(s.amount.trim().normalize('NFC').toUpperCase());
    agentRequire(fields.every(Boolean)&&new Set(fields).size===fields.length,
      'Choose distinct key and amount columns on each side.');
  }
  agentRequire(args.left.keys.length===args.right.keys.length,'Use the same number of keys in the same order.');
  agentRequire(!!args.left.amount===!!args.right.amount&&(args.left.amount||args.decimals==null&&args.tolerance==null),
    'Choose an amount on each side or omit amounts, rounding and tolerance.');
  agentRequire(args.group==null||args.status==null,'Choose a group or a status filter.');
}
function reconciliationSource(scope,spec,visibleOnly){
  const data=agentTableSource(scope,{...spec,visibleOnly});
  const {i,xs,columns,title,hidden}=data.input;
  agentRequire(data.rows.length,'Choose at least one visible data row on each side.');
  function resolve(name){
    try{return analysisField(columns,name)}
    catch{throw new WorkbookToolError('Use an existing visible heading for each key and amount.')}
  }
  const keys=spec.keys.map(resolve),amount=spec.amount?resolve(spec.amount):null;
  const selected=amount?[...keys,amount]:keys;
  const indices=selected.map(key=>columns.indexOf(key));
  const cells=[];
  for(let r=0;r<data.rows.length;r++)for(const j of indices)cells.push(data.frame.cells[r*columns.length+j]);
  const frame={columns:selected,cells};
  const info={source:title,sheet:book.sheets[i].name,keys,amount,rows:data.rows.length,omittedRows:hidden};
  const keyColumns=indices.slice(0,keys.length).map(j=>xs[j]),amountColumn=amount?xs[indices.at(-1)]:null;
  return {info,plan:{frame,keys,...(amount?{amount}:{})},i,rows:data.rows,keyColumns,amountColumn};
}
function reconcileSources(scope,args){
  validateReconciliation(args);
  const left=reconciliationSource(scope,args.left,args.visibleOnly);
  const right=reconciliationSource(scope,args.right,args.visibleOnly);
  const {duplicates='review',text='exact',decimals,tolerance}=args;
  const request={left:left.plan,right:right.plan,duplicates,text,
    ...(decimals==null?{}:{decimals:String(decimals)}),...(tolerance==null?{}:{tolerance:String(tolerance)})};
  const report=agentTableCalculate(engine.reconcile_tables,request);
  const checked=report.groups.length,passed=report.matched;
  const rows=left.info.rows+right.info.rows,omittedRows=left.info.omittedRows+right.info.omittedRows;
  const statusCounts=Object.fromEntries(Object.keys(reconciliationStatuses).map(key=>[key,report[key]]));
  let affected=0;
  for(const g of report.groups)if(g.status!=='matched')affected+=g.left.length+g.right.length;
  const summary={left:left.info,right:right.info,duplicates,text,visibleOnly:!!args.visibleOnly,
    ...(left.info.amount?{decimals:decimals??null,tolerance:tolerance??0}:{}),
    rows,omittedRows,checked,passed,failed:checked-passed,ok:checked===passed,affected,repeated:report.repeated,statusCounts};
  return {summary,left,right,groups:report.groups};
}
function reconciliationBadAmount(g,side,n){
  const rows=g['bad_'+side];
  return rows[lowerBound(rows,n)]===n;
}
function reconciliationPoint(data,g,side,row){
  const s=data[side],rows=g[side];
  if(!rows.length)return null;
  const bad=g['bad_'+side][0],n=row||bad||rows[0],y=s.rows[n-1];
  const key=agentAddress(s.i,s.keyColumns[g.bad_key?g.bad_key-1:0],y);
  const amount=s.amountColumn==null?null:agentAddress(s.i,s.amountColumn,y);
  const address=g.status==='invalid_amount'||g.status==='difference'?amount:key;
  return {address,key,amount};
}
function reconciliationItem(data,i,showAmounts=false){
  const g=data.groups[i],item={group:i+1,status:g.status};
  for(const side of ['left','right']){
    const point=reconciliationPoint(data,g,side);
    item[side]=point?{address:point.address,rows:g[side].length}:null;
    if(point&&showAmounts&&data.summary.left.amount)item[side].total=analysisNumber(g[side+'_total']);
  }
  const right=g.status==='duplicate'?g.left.length<2:g.status==='invalid_amount'?!g.bad_left.length:!item.left;
  item.address=(right?item.right:item.left).address;
  if(showAmounts&&data.summary.left.amount)item.delta=analysisNumber(g.delta);
  return item;
}
function reconciliationIndices(data,status){
  const indices=[];
  for(const [i,g] of data.groups.entries()){
    if(status==='all'||status===g.status||status==='exceptions'&&g.status!=='matched')indices.push(i);
  }
  return indices;
}
function agentReconcile(scope,args){
  const data=reconcileSources(scope,args);
  if(args.group!=null){
    const i=args.group-1,g=data.groups[i];
    agentRequire(g,'Use a group number returned by this comparison.');
    const total=g.left.length+g.right.length,{offset=0,limit=12}=args,members=[];
    for(let j=offset;j<Math.min(total,offset+limit);j++){
      const side=j<g.left.length?'left':'right';
      const n=side==='left'?g.left[j]:g.right[j-g.left.length];
      const {key,amount}=reconciliationPoint(data,g,side,n);
      members.push({side,key,...(amount?{amount}:{}),invalidAmount:reconciliationBadAmount(g,side,n)});
    }
    const next=offset+members.length;
    return {...data.summary,total:1,items:[reconciliationItem(data,i,args.showAmounts)],next:null,
      members:{total,items:members,next:next<total?next:null}};
  }
  const status=args.status||'exceptions',page=agentPage(reconciliationIndices(data,status),args);
  return {...data.summary,status,...page,items:page.items.map(i=>reconciliationItem(data,i,args.showAmounts))};
}
