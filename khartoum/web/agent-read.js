'use strict';
function agentValue({i,x,y},calc=model){
  const v=calc.getCell(i,y+1,x+1);
  if(!v?.type)return {type:'blank',value:null};
  if(v.type===1){
    const value=+v.text,display=renderedValue(v.formatted,value,sheetCellStyle(book.sheets[i],x,y));
    if(!Number.isFinite(value))return {type:'error',value:'#NUM!'};
    return {type:'number',value,...(display!==String(value)?{display:agentText(display)}:{})};
  }
  if(v.type===4)return {type:'boolean',value:v.text==='TRUE'};
  return {type:v.type===16?'error':'text',value:agentText(v.text),...(v.text.length>160?{clipped:true}:{})};
}
function agentCell(scope,point){
  const {i,x,y,address}=point,cell=model.getCell(i,y+1,x+1);
  const source=model.getCellContent(i,y+1,x+1),out={address,...agentValue(point)};
  if(source.startsWith('=')){
    out.formula=true;
    if(scope.formulas){
      out.source=agentText(source,512);
      if(source.length>512)out.sourceClipped=true;
    }
  }
  const shape=cell?.array;
  if(shape?.DynamicAnchor||shape?.ArrayAnchor)out.shape=shape.DynamicAnchor||shape.ArrayAnchor;
  if(shape?.DynamicChild||shape?.ArrayChild)out.arrayMember=true;
  return out;
}
// Visible single-input scenarios make useful starting points for a sweep.
// No saved scenario is applied or consulted if its input is out of scope.
function agentScenarios(scope,i){
  const s=book.sheets[i],groups=new Map();
  for(const row of s.scenarios||[]){
    if(row.hidden||row.inputs.length!==1)continue;
    const {address,value}=row.inputs[0],[x,y]=position(address);
    if(!scope.visible(i,x,y)||!value.trim()||!Number.isFinite(+value))continue;
    const input=agentAddress(i,x,y);
    if(!groups.has(input)){
      if(groups.size>=4)continue;
      groups.set(input,new Set());
    }
    const entries=groups.get(input);
    if(entries.size<12)entries.add(+value);
  }
  if(!groups.size)return [];
  const watch=(s.scenarioResults||[]).map(position).filter(([x,y])=>scope.visible(i,x,y))
    .slice(0,8).map(([x,y])=>agentAddress(i,x,y));
  return Array.from(groups,([input,options])=>({input,values:[...options],watch}));
}
function agentOverview(scope,args){
  const page=agentPage(scope.tabs(args.sheet),args);
  const items=page.items.map(i=>{
    const s=book.sheets[i];
    let cells=0,formulas=0,errors=0,l=maxCols,t=maxRows,r=-1,d=-1;
    for(const [key,v] of model.results[i].cells){
      const x=key%maxCols,y=Math.floor(key/maxCols);
      if(!scope.visible(i,x,y))continue;
      cells++;
      if(model.inputs[i].get(key)?.startsWith('='))formulas++;
      if(v.type===16)errors++;
      l=Math.min(l,x);r=Math.max(r,x);t=Math.min(t,y);d=Math.max(d,y);
    }
    const tables=[];
    for(const table of s.tables||[]){
      const [left,top,right]=table.range,columns=[];
      for(let x=left;x<=right&&columns.length<12;x++){
        if(scope.visible(i,x,top))columns.push(agentText(table.columns[x-left].name,60));
      }
      if(!columns.length)continue;
      tables.push({name:table.name,range:selectionAddress(table.range),columns,
        ...(table.queryName?{refreshable:true}:{})});
      if(tables.length===4)break;
    }
    const scenarios=agentScenarios(scope,i);
    return {sheet:s.name,used:cells?selectionAddress([l,t,r,d]):null,cells,formulas,errors,tables,
      ...(scenarios.length?{scenarios}:{}),
      ...((s.tables?.length||0)>tables.length?{partialTableList:true}:{}),...(s.query||s.workbookSource?{refreshable:true}:{})};
  });
  return {...page,items,calculation:model.calculationMode,...(model.precisionAsDisplayed?{precisionAsDisplayed:true}:{}),dateOrder:model.dateOrder,
    calendar:model.calendarLanguage,dateSystem:model.date1904?'1904':'1900',formulaSources:scope.formulas};
}
function agentRange(scope,{range}){
  const {i,range:[l,t,r,d]}=scope.area(range);
  agentRequire((r-l+1)*(d-t+1)<=128,'Read at most 128 cells at a time.');
  const cells=[];
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++)cells.push(agentCell(scope,scope.at(i,x,y)));
  return {cells};
}
function agentMatches(scope,{sheet,offset=0,limit=12},match){
  const items=[];let total=0;
  for(const i of scope.tabs(sheet)){
    const cells=model.results[i].cells;
    for(const key of [...cells.keys()].sort((a,b)=>a-b)){
      const x=key%maxCols,y=Math.floor(key/maxCols);
      if(!scope.visible(i,x,y)||!match(cells.get(key),i,x,y))continue;
      if(total>=offset&&items.length<limit)items.push(agentCell(scope,scope.at(i,x,y)));
      total++;
    }
  }
  return {items,total,next:offset+items.length<total?offset+items.length:null};
}
function agentFind(scope,args){
  const fold=value=>value.normalize('NFC').toUpperCase(),query=fold(args.text);
  return agentMatches(scope,args,(v,i,x,y)=>{
    if(fold(v.text).includes(query))return true;
    return v.type===1&&fold(renderedValue(v.formatted,+v.text,sheetCellStyle(book.sheets[i],x,y))).includes(query);
  });
}
function agentErrors(scope,args){return agentMatches(scope,args,v=>v.type===16)}
function agentProfile(scope,{table,range,headings=true,rows=1000,matchCase=true}){
  agentRequire(!!range!==!!table,'Specify a table name or a rectangular range.');
  let source;
  const options={header:headings};
  if(table){
    const match=tableByName(table);
    agentRequire(match&&scope.tabs().includes(match.i),'Choose a table in a permitted worksheet.');
    options.table=match.table;
    source={i:match.i,range:match.table.range};
  }else source=scope.area(range);
  const {i}=source;
  if(source.range[1]===source.range[3])options.header=false;
  agentRequire(source.range[2]-source.range[0]<24,'Profile up to 24 columns at once.');
  let input,data;
  try{
    input=profileSheetSource(i,source.range,options);
    data=input.read(Math.min(rows,input.capacity,input.available));
  }catch{throw new WorkbookToolError('Choose a smaller range without restricted or concealed cells.')}
  const stats=profileColumns(data.frame,!matchCase);
  const columns=stats.map((p,j)=>{
    const address=n=>n?agentAddress(i,input.xs[j],data.rows[n-1]):undefined;
    const summary={column:col(input.xs[j]),name:agentText(input.columns[j],100),type:profileType(p),
      valid:p.valid,errors:p.errors,empty:p.empty,emptyStrings:p.empty_text,distinct:p.distinct,unique:p.unique,
      firstError:address(p.first_error),firstEmpty:address(p.first_empty),firstRepeat:address(p.first_repeat)};
    for(const k of ['minimum','maximum','total','average','deviation']){
      const raw=p[k];
      if(raw)summary[k]=raw[0]==='n'?+raw.slice(1):transformText(raw);
    }
    if(summary.type==='Mixed')summary.types={numbers:p.numbers,logical:p.booleans,dates:p.dates,times:p.times,text:p.texts};
    summary.frequent=p.common.slice(0,4).map(({row,count})=>({
      value:agentText(transformText(data.frame.cells[(row-1)*input.xs.length+j]),80),count,first:address(row)
    }));
    return summary;
  });
  return {sheet:book.sheets[i].name,rows:data.rows.length,visibleRows:input.available,
    sampled:data.rows.length<input.available,matchCase,columns};
}
function agentTrace(scope,{address,direction='precedents',depth=1,limit=12}){
  const start=scope.point(address);
  const {edges,cut}=traceLevels(start.id,direction,depth,scope.visibleId,scope.visibleRange);
  const items=[];
  for(const {owner,first,last,depth} of edges){
    if(![owner,first,last].every(scope.visibleId))continue;
    const target=auditPoint(owner),head=auditPoint(first),end=auditPoint(last);
    if(head.i!==end.i)continue;
    items.push({depth,formula:agentAddress(target.i,target.x,target.y),
      reads:agentAddress(head.i,head.x,head.y)+(first===last?'':':'+end.addr)});
    if(items.length>limit)break;
  }
  return {start:agentCell(scope,start),direction,items:items.slice(0,limit),partial:cut||items.length>limit};
}
// Compare typed results before any number, date or currency formatting.
// Do not compare a clipped display label or coerce text that resembles a
// number. A blank, an empty formula string and zero are distinct.
function agentCheckRule({rule='equals',expected,tolerance}){
  if(tolerance!==undefined)agentRequire(rule==='equals'&&typeof expected==='number',
    'An absolute tolerance requires numeric equality.');
  if(rule==='minimum'||rule==='maximum')agentRequire(typeof expected==='number',
    'Use a number for a minimum or maximum.');
  if(rule==='error')agentRequire(typeof expected==='string'&&expected.startsWith('#'),
    'Give an Excel error code for an error check.');
}
function agentCheckCells(scope,{checks}){
  const calc=scope.calc||model;
  agentRequire(!calc.pendingCalculation?.size,'Recalculate the workbook before checking values.');
  const items=checks.map(check=>{
    agentCheckRule(check);
    const point=scope.point(check.address),actual=agentValue(point,calc);
    const {rule='equals',expected,tolerance}=check;
    const type=rule==='error'?'error':expected===null?'blank':typeof expected==='string'?'text':typeof expected;
    let passed=false;
    if(!actual.clipped&&type===actual.type){
      if(rule==='minimum')passed=actual.value>=expected;
      else if(rule==='maximum')passed=actual.value<=expected;
      else if(tolerance!==undefined)passed=Math.abs(actual.value-expected)<=tolerance;
      else passed=actual.value===expected;
    }
    return {...check,rule,address:point.address,actual,passed};
  });
  const passed=items.filter(item=>item.passed).length;
  return {checked:items.length,passed,failed:items.length-passed,ok:passed===items.length,items};
}

function agentWorksheetLinks(scope,args){
  agentRequire(!model.pendingCalculation?.size,'Recalculate the workbook before checking worksheet links.');
  agentRequire(args.sheet!==undefined||args.direction===undefined&&args.depth===undefined,
    'Choose a focus sheet when specifying a direction or depth.');
  const network=worksheetNetwork(scope);
  const focus=args.sheet===undefined?null:scope.tabs().indexOf(scope.tabs(args.sheet)[0]);
  const layout=worksheetLayout(network,focus);
  const direction=args.direction||'both',depth=args.depth??(focus==null?maxSheets:1);
  const view=worksheetSubset(layout,direction,depth);
  const page=agentPage(view.links,args);
  const items=page.items.map(e=>{
    const source=layout.nodes[e.from],target=layout.nodes[e.to];
    const fields=focus==null?{}:{level:worksheetLinkLevel(layout,e,direction)};
    return {from:source.name,to:target.name,...fields,formulas:e.formulas,references:e.refs.length,
      mutual:source.group===target.group,example:worksheetExample(e.refs[0])};
  });
  const note='Visible formula references only. A sheet can both read and supply another sheet without a circular cell formula.';
  return {...(focus==null?{}:{sheet:layout.nodes[focus].name,direction,depth}),sheets:view.nodes.length,
    formulas:view.formulas,...page,items,partial:layout.partial,note};
}
