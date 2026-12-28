'use strict';
// An issue is an error in the current calculation or an original Excel
// formula that no longer matches its saved result. Never mix the two
// populations. Counts and paths cover the granted slice only.
const issueGraphSize='Narrow the trace to a sheet with at most 50,000 issues and 250,000 stored links.';
const issueGraphWork='Select one worksheet or reduce the number of overlapping ranges.';
const issueUnavailable='Choose a visible issue within this trace.';
function issueArguments({address,start,requireClean,includeInputs}){
  agentRequire(!includeInputs||!address&&!start&&!requireClean,
    'Request shared inputs only with an issue overview.');
  agentRequire(!address||!start,'Choose a group with start or a destination with address.');
  agentRequire(!requireClean||!address&&!start,'Use requireClean with an overview of the visible sheets or one whole sheet.');
}
const visibleErrorCodes=new Set(('#DIV/0! #REF! #VALUE! #N/A #NAME? #NUM! #NULL! #SPILL! #CALC! #CYCLE! '+
  '#CIRC! #GETTING_DATA #BLOCKED! #CONNECT! #FIELD! #UNKNOWN! #BUSY! #PYTHON!').split(' '));
function issueTemplate(i,kind,cell,x,y){
  if(!cell.formula)return i+'\n'+kind+'\ninput';
  if(cell.origin!=null)return i+'\n'+kind+'\noutput '+cell.origin;
  return i+'\n'+kind+'\n'+(cell.mode||'cell')+'\n'+formulaR1C1(cell.source,x,y);
}
// A calendar can affect TEXT even if every source date is a number.
// Inspect only a literal format on a built-in call. The policy receives
// one flag. Quoted words and escaped characters are not fields.
function issueCalendarText(source,positions){
  let offset=1,point=0;
  for(const frame of functionFrames(source,',')){
    if(frame.name!=='TEXT'||frame.commas.length!==1||frame.close==null)continue;
    // Formula tokens use code points after '='. Frames use UTF-16.
    point+=Array.from(source.slice(offset,frame.start)).length;
    offset=frame.start;
    if(!positions.has(point))continue;
    const arg=source.slice(frame.commas[0]+1,frame.close).trim();
    if(!/^"(?:[^"]|"")*"$/.test(arg))continue;
    const mask=arg.slice(1,-1).replaceAll('""','"').replace(/"[^"]*"|[\\_*].|\[[^\]]*\]/gu,'');
    if(/[ymdhsåt]|aaa/i.test(mask))return true;
  }
  return false;
}
// Expose only standard function names and fixed categories. A formula
// mentioning a source or clock need not have taken that branch.
function issueHints(source){
  if(!source.startsWith('='))return {};
  const hints={},calls=new Set(),textCalls=new Set();
  localLinkFormula(source,()=>{hints.external=true});
  for(const {token,start} of tokensOf(source)){
    if(!token.call||token.sheet||token.local)continue;
    const fn=token.Ident.toUpperCase();
    if(calls.size<3&&bloodFunctions.has(fn))calls.add(fn);
    if(fn==='TODAY'||fn==='NOW')hints.clock=true;
    if(fn==='DATEVALUE'||fn==='TIMEVALUE')hints.calendar=true;
    if(fn==='TEXT')textCalls.add(start);
  }
  if(!hints.calendar&&textCalls.size&&issueCalendarText(source,textCalls))hints.calendar=true;
  if(calls.size)hints.fn=[...calls].join(' · ');
  return hints;
}
function* issuePositions(tabs,saved){
  if(saved){
    const names=new Map(tabs.map(i=>[book.sheets[i].name,i]));
    for(const [name,key,type,text] of saved){
      const i=names.get(name);
      if(i!=null)yield {i,key,type,text};
    }
  }else for(const i of tabs)for(const [key,cell] of model.results[i].cells)yield {i,key,cell};
}
function* issueScan(scope,{basis='errors',sheet,requireClean}){
  const saved=basis==='saved'&&importBaselines.get(importChecks.get(book));
  agentRequire(basis!=='saved'||saved,'Open the original Excel workbook with saved formula results.');
  const tabs=scope.tabs(sheet),templates=new Map(),rows=[],rectangles=new Map();
  let checked=0,visited=0,skipped=false,chars=0,outputs=0;
  for(const item of issuePositions(tabs,saved)){
    if(++visited%512===0)yield;
    const {i,key}=item,x=key%maxCols,y=Math.floor(key/maxCols);
    if(!scope.visible(i,x,y))continue;
    const value=item.cell||model.results[i].cells.get(key);
    const formula=model.inputs[i].get(key)?.startsWith('=');
    if(saved?formula&&sameExcelResult(item.type,item.text,value):value.type!==16){checked++;continue}
    const id=i*tabStride+key;
    // A child never authorizes an unseen anchor or sibling. Check each
    // rectangle once. Discard incomplete rectangles as one unit.
    let cell;
    if(value?.array){
      const owner=value.array.ArrayChild||value.array.DynamicChild;
      const origin=owner?auditId(i,owner[1]-1,owner[0]-1):id;
      if(!rectangles.has(origin)){
        const shape=model.results[i].cells.get(origin%tabStride)?.array;
        const [w,h]=shape?.ArrayAnchor||shape?.DynamicAnchor||[0,0];
        let read;
        if(w*h>0&&w*h<=4096){
          outputs+=w*h;agentRequire(outputs<=250000,issueGraphWork);
          const test=changeReader(scope).read;
          try{test({i,x,y});read=test}catch(error){if(!(error instanceof WorkbookToolError))throw error}
        }
        rectangles.set(origin,read);
      }
      cell=rectangles.get(origin)?.({i,x,y});
    }else{
      try{cell=changeCell(scope,{i,x,y})}catch(error){if(!(error instanceof WorkbookToolError))throw error}
    }
    if(!cell){skipped=true;continue}
    checked++;
    agentRequire(rows.length<50000,issueGraphSize);
    chars+=cell.source.length;
    agentRequire(chars<=16*1024*1024,'Trace a smaller sheet with fewer formula characters.');
    const code=value?.type===16&&visibleErrorCodes.has(value.text)?value.text:'Error';
    const kind=saved?(!formula?'Formula lost':resultChangeKind(item.type,item.text,value)):code;
    const template=issueTemplate(i,kind,cell,x,y);
    if(!templates.has(template))templates.set(template,{index:templates.size,...issueHints(cell.source)});
    const {index,...hints}=templates.get(template);
    rows.push({id,pattern:index,origin:cell.origin,formula:cell.formula,details:{kind,...hints,
      ...(cell.mode||cell.origin!=null?{array:true}:{}),...(saved&&code!=='Error'?{error:code}:{})}});
    if(rows.length%128===0)yield;
  }
  if(requireClean){
    agentRequire(checked,'No visible results to check.');
    agentRequire(!skipped,'Some results cannot be inspected. Review suppressed cells or large arrays before requiring a clean trace.');
  }
  rows.sort((a,b)=>a.id-b.id);
  return {rows,checked,tabs,skipped};
}
// The regular dependency index is unavailable for some arrays, filters,
// volatile workbooks and numeric fast paths. Capture a full pass privately
// at the original time. Refuse the graph if it changes any result.
function* issueReadIndex(){
  if(model.dependencies?.reads)return model.dependencies.reads;
  if(model.observedReads)return model.observedReads;
  const trial=trialModel([]);
  trial.captureReads=true;
  const test=yield {trial,copy:book,now:model.lastCalculation,phase:'Checking formula reads',operation:'Trace issues'};
  agentRequire(sameAgentResults(model,test),'The calculation changed during the trace. Stabilize volatile formulas and try again.');
  agentRequire(test.observedReads,'The dependency list is incomplete. Use a smaller workbook.');
  return test.observedReads;
}
// Use the narrower of the row and column indexes for rectangles. Never
// expand a whole column. Reject a range crossing the visibility boundary
// in its entirety. Overlapping reads contribute at most one edge per pair.
function* issueLinks(scope,{rows,tabs},positions,reads){
  const n=rows.length,links=[],bands=[],allowed=new Set(tabs);
  const ids=rows.map(row=>row.id),regions=new Map(),unions=new Map();
  const transpose=id=>id-id%tabStride+id%maxCols*maxRows+Math.floor(id%tabStride/maxCols);
  let columns,partial=false,work=0,stored=0,total=0;
  function budget(amount){
    work+=amount;
    agentRequire(work<=4000000,issueGraphWork);
  }
  function record(amount){
    stored+=amount;
    agentRequire(stored<=250000,issueGraphSize);
  }
  function intersect(first,last,inputs){
    const i=Math.floor(first/tabStride);
    if(!allowed.has(i)||i!==Math.floor(last/tabStride)){partial=true;return}
    if(sheetProtected(book.sheets[i]))budget(Math.min(4097,
      (last%maxCols-first%maxCols+1)*(Math.floor((last-first)/maxCols)+1)));
    if(!scope.visibleRange(first,last)){partial=true;return}
    const l=first%maxCols,r=last%maxCols;
    const start=lowerBound(ids,first),end=lowerBound(ids,last+1);
    if(start===end)return;
    if(end-start>32&&r-l<maxCols-1){
      if(!columns)columns=ids.map(transpose).sort((a,b)=>a-b);
      const a=lowerBound(columns,transpose(first)),b=lowerBound(columns,transpose(last)+1);
      if(b-a<end-start){
        budget(b-a);
        for(let k=a;k<b;k++){
          const off=columns[k]%tabStride;
          const id=i*tabStride+off%maxRows*maxCols+Math.floor(off/maxRows);
          if(id>=first&&id<=last)inputs.push(positions.get(id));
        }
        return;
      }
    }
    budget(end-start);
    for(let k=start;k<end;k++)if(ids[k]%maxCols>=l&&ids[k]%maxCols<=r)inputs.push(k);
  }
  // Merge overlapping ranges read by an owner before counting links.
  // Copies reading the same rectangles share this one union, regardless
  // of argument order. Direct reads already covered by the union drop out.
  function append(j,direct,shared){
    if(shared.size){
      const key=[...shared.keys()].sort((a,b)=>a-b).join(',');
      let region=unions.get(key);
      if(!region){
        const seen=new Set();
        for(const set of shared.values()){
          budget(set.length);
          for(const input of set)seen.add(input);
        }
        record(seen.size);
        const band={inputs:[...seen],owners:[]};
        bands.push(band);
        region={seen,band};unions.set(key,region);
      }
      record(1);
      region.band.owners.push(j);
      total+=region.seen.size;
      for(const input of direct)if(region.seen.has(input))direct.delete(input);
    }
    record(direct.size);
    for(const input of direct)links.push(input*n+j);
    total+=direct.size;
  }
  for(const [j,{id,origin,formula}] of rows.entries()){
    if(j%256===0)yield;
    if(!formula)continue;
    if(origin!=null&&positions.has(origin)){
      record(1);links.push(positions.get(origin)*n+j);total++;
      continue;
    }
    // An output can fail even when its anchor succeeds. Its only available
    // read set is the recorded set for the entire array expression.
    const pairs=reads.get(origin??id);
    if(!pairs)continue;
    const direct=new Set(),shared=new Map();
    for(let k=0;k<pairs.length;k+=2){
      if(k&&k%4096===0)yield;
      budget(1);
      const first=pairs[k],last=pairs[k+1];
      if(first===last){
        const index=positions.get(first);
        if(index!=null)direct.add(index);
        else if(!allowed.has(Math.floor(first/tabStride))||!scope.visibleId(first))partial=true;
        continue;
      }
      const key=first+':'+last;
      let region=regions.get(key);
      if(!region){
        const inputs=[];
        intersect(first,last,inputs);
        region={index:regions.size,inputs};regions.set(key,region);
      }
      if(region.inputs.length>=16)shared.set(region.index,region.inputs);
      else for(const input of region.inputs)direct.add(input);
    }
    append(j,direct,shared);
  }
  return {links,bands,total,partial};
}
// Require direct reads by two different affected formulas, including a
// starting cell. A running balance can read one rate on every line but have
// only one start. Reject descendants alone, rectangular reads and cycles.
function* issueSharedInputs(scope,scan,reads,{source,cycle}){
  const hits=new Map(),allowed=new Set(scan.tabs);
  for(const [j,{id,formula,origin}] of scan.rows.entries()){
    if(j%256===0)yield;
    if(!formula||origin!=null||cycle[j]!==scan.rows.length)continue;
    const pairs=reads.get(id);
    if(!pairs)continue;
    const seen=new Set();
    for(let k=0;k<pairs.length;k+=2){
      const input=pairs[k],i=Math.floor(input/tabStride);
      if(input!==pairs[k+1]||seen.has(input)||!allowed.has(i)||!scope.visibleId(input))continue;
      const key=input%tabStride;
      if(model.results[i].cells.get(key)?.type!==1||model.inputs[i].get(key)?.startsWith('='))continue;
      seen.add(input);
      let hit=hits.get(input);
      if(!hit){hit={id:input,starts:0,reads:0};hits.set(input,hit)}
      hit.reads++;
      if(source[j]===j)hit.starts++;
    }
  }
  const items=[];
  let tested=0;
  const leads=[...hits.values()].filter(v=>v.starts&&v.reads>1);
  leads.sort((a,b)=>b.starts-a.starts||b.reads-a.reads||a.id-b.id);
  for(const {id,starts,reads} of leads){
    if(++tested%128===0)yield;
    const {i,x,y}=auditPoint(id);
    try{
      const cell=changeCell(scope,{i,x,y}),calendar=agentSerialType(cell.raw[0]);
      const address=agentAddress(i,x,y);
      // Zero only checks that the existing slot accepts numbers. No
      // calculation is performed and no value is proposed here.
      agentInput(scope,address,0,calendar);
      items.push({address,starts,...(reads>starts?{reads}:{}),...(calendar?{calendar}:{})});
      if(items.length===8)break;
    }catch(error){if(!(error instanceof WorkbookToolError))throw error}
  }
  return items;
}
// One open dialog or one immutable reader can retain a prepared graph.
// Cache keys bind it to one model, permission scope, sheet selection and
// population. No proposal check or fresh replay uses that graph.
function* issueTraceSteps(scope,args,memo){
  issueArguments(args);
  agentRequire(!model.pendingCalculation?.size,'Recalculate pending formulas before tracing issues.');
  const {address,start,basis='errors',requireClean}=args;
  const focus=address||start?scope.point(address||start):null;
  const prepared=memo&&memo.scope===scope&&memo.calc===model&&memo.basis===basis&&memo.sheet===args.sheet&&!requireClean;
  const scan=prepared?memo.scan:yield* issueScan(scope,args);
  const {rows,checked,skipped}=scan,n=rows.length;
  const positions=prepared?memo.positions:new Map(rows.map(({id},index)=>[id,index]));
  const target=focus?positions.get(focus.id):null;
  if(focus)agentRequire(target!=null,issueUnavailable);
  const reads=prepared?memo.reads:n?yield* issueReadIndex():null;
  const edges=prepared?memo.edges:yield* issueLinks(scope,scan,positions,reads);
  const {links,bands,partial}=edges;
  const graph=prepared&&memo.graph&&(!address||memo.address===address)?memo.graph:
    agentTableCalculate(engine.trace_issues,{patterns:rows.map(row=>row.pattern),links,bands,focus:address?target+1:0});
  if(memo&&graph!==memo.graph)Object.assign(memo,{scope,calc:model,basis,sheet:args.sheet,positions,scan,reads,edges,graph,address});
  const {source,distance,group,parent,toward,cycle,multiple}=graph;
  const groups=new Map(),paths=[];
  let starts=0,shared=0,cycles=0;
  for(let i=0;i<n;i++){
    const root=group[i];
    if(!groups.has(root))groups.set(root,{root,starts:0,shared:0,count:0,last:i});
    const row=groups.get(root);
    row.count++;
    if(distance[i]>distance[row.last])row.last=i;
    if(cycle[i]===i)cycles++;
    if(multiple[i]){row.shared++;shared++}
    if(source[i]===i){
      row.starts++;starts++;
      if(address&&toward[i]!==n)paths.push(i);
    }
  }
  const at=index=>{
    const id=rows[index].id;
    return agentAddress(Math.floor(id/tabStride),id%maxCols,Math.floor(id%tabStride/maxCols));
  };
  const describe=i=>({address:at(i),...rows[i].details,...(cycle[i]<n?{loop:at(cycle[i])}:{})});
  // Retain both endpoints, show the exact hop count, and make omissions
  // explicit. Count a shared destination once in the overview but make
  // every reachable starting point available when it is selected.
  function route(i,forward=false){
    const path=[i],next=forward?toward:parent;
    while(next[i]!==i){i=next[i];path.push(i)}
    if(!forward)path.reverse();
    const clipped=path.length>8;
    return {hops:path.length-1,path:(clipped?[...path.slice(0,4),...path.slice(-4)]:path).map(at),...(clipped?{clipped:true}:{})};
  }
  const base={basis,checked,issues:n,starts,groups:groups.size,cycles,shared,links:edges.total,partial:partial||skipped,
    note:'Recorded reads between visible issues only. A range can include unused values. Paths suggest where to look. They cannot prove a cause.'};
  if(args.includeInputs)base.inputs=yield* issueSharedInputs(scope,scan,reads,graph);
  if(requireClean)Object.assign(base,{requireClean:true,failed:n,passed:checked-n,ok:n===0});
  if(address){
    const page=agentPage(paths,args);
    return {...base,view:'paths',target:describe(target),...page,items:page.items.map(i=>({...describe(i),group:at(group[i]),...route(i,true)}))};
  }
  if(start){
    const root=group[target],members=[];
    for(let j=0;j<n;j++)if(group[j]===root)members.push(j);
    members.sort((a,b)=>distance[a]-distance[b]||a-b);
    const page=agentPage(members,args);
    return {...base,view:'group',start:describe(root),...page,items:page.items.map(i=>({...describe(i),shared:multiple[i],...route(i)}))};
  }
  const page=agentPage([...groups.values()].sort((a,b)=>b.count-a.count||a.root-b.root),args);
  return {...base,view:'overview',...page,items:page.items.map(({root,count,starts,shared,last})=>
    ({...describe(root),count,starts,shared,...route(last)}))};
}
function agentIssueTrace(scope,args,memo=null){
  return withAgentWorkbook(book,scope.calc||model,()=>finishWorkbookSteps(issueTraceSteps(scope,args,memo),agentCalculateStep));
}
