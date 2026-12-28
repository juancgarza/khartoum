'use strict';
// Compare visible cells at the same coordinates on the two sheets. Each
// calculation belongs to the selected workbook. A plan review can substitute
// its private model but never supplies formula text to the comparison.
const rangeChangeLabels={
  input:'Input changed',input_added:'Input added',input_cleared:'Input cleared',
  formula:'Formula edited',formula_added:'Formula added',formula_removed:'Formula removed',result:'Result changed'
};
const rangeReviewRules={unchanged:'No changes',formulas:'No formula edits',errors:'No new errors',values:'Same values'};
function rangeChangeKind(raw){
  if(!raw)return 'blank';
  return {n:'number',b:'logical',d:'date',t:'time',e:'error',s:'text'}[raw[0]];
}
function rangeChangeNumber(raw){
  return raw?.[0]==='n'||raw?.[0]==='b'?changeValue(raw):null;
}
function rangeVersion(grant,request){
  const scope=agentScope(grant),{i,range:area}=scope.area(request),[l,t,r,d]=area;
  const size=(r-l+1)*(d-t+1);
  agentRequire(size<=4096,'Choose one rectangular range with at most 4,096 cells.');
  agentRequire(!model.pendingCalculation?.size,'Recalculate both workbooks before comparing ranges.');
  agentRequire(scope.visibleRange(auditId(i,l,t),auditId(i,r,d)),changeScopeError);
  const s=book.sheets[i];
  if(s.rules?.some(entry=>entry.rule.format?.numFmt||entry.rule.show_value===false)){
    const span=(a,z)=>Array.from({length:z-a+1},(_,j)=>a+j);
    prepareRuleWindow(model,i,span(l,r),span(t,d));
  }
  const {read,arrays}=changeReader(scope,area);
  const cells=[],formulas=[],serials=new Map(),saved={formulas:0,matched:0,close:0,different:0,unavailable:0};
  let bytes=0,index;
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
    const {raw,source,formula,serial}=read({i,x,y});
    if(raw[0]==='d'||raw[0]==='t')serials.set(cells.length,+serial);
    if(formula){
      index??=changeSavedIndex(i,area);
      saved.formulas++;saved[changeSavedStatus(index.get(y*maxCols+x),model.getCell(i,y+1,x+1))]++;
    }
    const expression=formula?source:'';
    bytes+=raw.length+expression.length;
    agentRequire(bytes<=16777216,'Use a smaller range with less than 16 MiB of data on each side.');
    cells.push(raw);formulas.push(expression);
  }
  return {i,area,saved,serials,dateSystem:book.date1904?'1904':'1900',source:{cells,formulas,columns:r-l+1,arrays}};
}
function rangeDifferences(before,after,tolerance=0){
  try{return agentTableCalculate(engine.compare_range,{before,after,tolerance:String(tolerance)})}
  catch(error){
    if(error?.message==='Compare arrays and spills with the same dimensions and anchor cells.')
      throw new WorkbookToolError(error.message);
    throw error;
  }
}
function rangeReview(grant,{range,rule='unchanged',tolerance=0,includeValues=false,requireSaved=false},reference){
  agentRequire(grant.formulas&&reference,'Allow formula access and attach the earlier workbook to compare a range.');
  agentRequire(model.lastCalculation===reference.calc.lastCalculation,'Open both files at the same calculation time.');
  const {i,area,source:after,saved:current}=rangeVersion(grant,range);
  const {source:before,saved:earlier}=withRevision(reference,()=>rangeVersion(grant,range));
  if(requireSaved)agentRequire(earlier.formulas+current.formulas>0&&[earlier,current].every(side=>side.formulas===side.matched),
    'Choose a range with formulas. Every formula in the range must exactly match its original saved result in each Excel file.');
  const data=rangeDifferences(before,after,tolerance);
  const [x,y,right]=area,width=right-x+1;
  const items=data.changes.map(({offset,kind,value,numeric,new_error:newError,cleared_error:clearedError})=>{
    const address=agentAddress(i,x+offset%width,y+Math.floor(offset/width));
    const a=before.cells[offset],b=after.cells[offset];
    const formulaChanged=kind.startsWith('formula');
    const passed=rule==='errors'?!newError:rule==='values'?!value:rule==='formulas'?!formulaChanged:false;
    const item={address,kind,formulaChanged,valueChanged:value,newError,clearedError,numeric,passed};
    if(includeValues){
      const earlier=rangeChangeNumber(a),current=rangeChangeNumber(b);
      Object.assign(item,{earlierType:rangeChangeKind(a),currentType:rangeChangeKind(b),earlier,current});
      if(typeof earlier==='number'&&typeof current==='number'&&Number.isFinite(current-earlier))item.difference=current-earlier;
    }
    return item;
  });
  const {inputs,formulas,results,numeric,values:changedValues,checked,new_errors:newErrors,cleared_errors:clearedErrors}=data;
  const failed=items.reduce((n,v)=>n+Number(!v.passed),0);
  return {basis:'recalculated',savedResults:{earlier,current},requireSaved,range:quoteSheet(book.sheets[i].name)+'!'+selectionAddress(area),rule,tolerance,
    changed:items.length,inputs,formulas,results,numeric,changedValues,newErrors,clearedErrors,
    checked,failed,passed:checked-failed,ok:failed===0,items};
}
function rangeReviewItems(items,show){
  switch(show){
    case 'failed':return items.filter(v=>!v.passed);
    case 'inputs':return items.filter(v=>v.kind.startsWith('input'));
    case 'formulas':return items.filter(v=>v.formulaChanged);
    case 'results':return items.filter(v=>v.kind==='result');
    case 'numeric':return items.filter(v=>v.numeric);
    case 'errors':return items.filter(v=>v.newError||v.clearedError);
    default:return items;
  }
}
function agentCompareRange(reader,args,reference,grant){
  const result=withAgentWorkbook(book,reader.calc||model,()=>rangeReview(grant,args,reference));
  return {...result,...agentPage(rangeReviewItems(result.items,args.show),args)};
}
