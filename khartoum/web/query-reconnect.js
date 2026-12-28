'use strict';
// Resolve only the selected queries and their dependencies. Equal basenames
// in different folders keep separate keys. The map never contains a path.
function requestedQueryInputs(pending,names){
  const byName=new Map(pending.waiting.map(c=>[c.name.toUpperCase(),c]));
  const required=new Set(),inputs=new Map();
  function include(record){
    if(required.has(record))return;
    required.add(record);
    for(const source of planSources(record.plan)){
      if(source.kind==='connection'){
        const other=byName.get(source.name.toUpperCase());
        if(other)include(other);
      }else if(source.kind==='fileRequest'){
        if(!inputs.has(source.key))inputs.set(source.key,[]);
        inputs.get(source.key).push({source,record});
      }
    }
  }
  for(const item of pending.waiting)if(names.has(item.name))include(item);
  return {inputs,required};
}
function unchangedQueryTarget(link,frame){
  const hit=tableByName(link.table);
  if(!hit)throw Error('The original table is missing.');
  const t=hit.table,s=book.sheets[hit.i],[l,top,r,d]=t.range;
  if(s.hidden||s.name!==link.sheet||t.queryName||JSON.stringify(t.range)!==JSON.stringify(link.range)||
    querySignature(s,r-l+1,d-top+1,l,top)!==link.check)
    throw Error('The original table is hidden, moved, edited or linked.');
  requireUnprotected(s);
  if(!t.header||t.totals||t.columns.some(c=>c.formula))throw Error('The table has totals, calculated columns or no header.');
  if(frame.columns.length!==t.columns.length||t.columns.some((c,i)=>c.name!==frame.columns[i]))
    throw Error('Output headers differ from the saved table.');
  return t;
}
function compareQueryTarget(link,frame){
  try{
    const table=unchangedQueryTarget(link,frame);
    const saved=transformFromRange({kind:'range',ref:table.name+'[#All]'});
    const total=Math.max(saved.cells.length,frame.cells.length),width=frame.columns.length;
    const [left,top]=table.range;
    let changed=0;
    const samples=[];
    for(let i=0;i<total;i++){
      const a=saved.cells[i],b=frame.cells[i];
      if(a===b)continue;
      if(/^[ndt]/.test(a)&&/^[ndt]/.test(b)){
        const x=+a.slice(1),y=+b.slice(1);
        if(Math.abs(x-y)<1e-11*Math.max(1,Math.abs(x),Math.abs(y)))continue;
      }
      changed++;
      if(samples.length<5)samples.push({cell:ref(left+i%width,top+1+Math.floor(i/width)),before:a,after:b});
    }
    return {link,changed,total,samples};
  }catch(error){return {link,problem:error.message}}
}
async function previewQueryFiles(pending,names,files,signal,progress=()=>{}){
  const initial=book,revision=storageState.latest;
  const {inputs,required}=requestedQueryInputs(pending,names);
  function currentPreview(){
    if(signal?.aborted)throw Error('File preview canceled.');
    if(book!==initial||storageState.latest!==revision||pendingQueryFiles.get(book)!==pending)
      throw Error('The workbook changed. Reopen the file preview.');
  }
  currentPreview();
  if(!required.size)throw Error('Choose a query.');
  const selected=[...inputs.keys()].map(k=>files.get(k));
  if(selected.some(f=>!f))throw Error('Choose a file for each required input.');
  if(selected.length)checkFileBatch(selected);
  const sources=new Map(),snapshots=[];
  let units=0;
  for(const [key,entries] of inputs){
    const file=files.get(key),workbook=entries[0].source.pick.format==='book';
    progress('Reading '+file.name);
    if(workbook&&!officeXMLFile.test(file.name))throw Error('Choose an Excel workbook for '+entries[0].source.name+'.');
    const opened=workbook?await openLinkFile(file,signal):null;
    currentPreview();
    const items=opened?workbookObjects(opened):null;
    for(const {source:request,record} of entries){
      currentPreview();
      const {pick}=request;
      let source,hidden=false;
      try{
        if(workbook){
          const data=importWorkbookBlock(opened,pick,items);
          source={kind:'file',name:file.name+' · '+pick.item,frame:data.frame,pick};
          hidden=data.hidden;
        }else source=await readQueryDocument(file,pick);
        validTransformSource(source);
      }catch(error){throw Error(record.name+' · '+error.message)}
      currentPreview();
      units+=JSON.stringify(source).length;
      if(units>32*1024*1024)throw Error('Select fewer inputs. Keep file snapshots below 32 MiB in total.');
      snapshots.push({name:record.name,source,hidden,recalculated:!!opened?.pending});
      sources.set(request,source);
    }
  }
  function bind(source){return sources.get(source)||source}
  const plans=pending.waiting.filter(r=>required.has(r)).map(({name,plan})=>({name,plan:{
    source:bind(plan.source),steps:plan.steps.map(step=>step.other?{...step,other:bind(step.other)}:step)
  }}));
  const records=[...book.transforms||[],...plans];
  validateTransforms({transforms:records});
  const local=localConnections(records,'file');
  if(plans.some(c=>!local(c.plan)))throw Error('A required local connection changed or is missing.');
  const session=transformationSession({signal,records}),results=[];
  let cells=0;
  for(const record of plans){
    progress('Checking '+record.name);
    const frame=await session.source({kind:'connection',name:record.name});
    currentPreview();
    cells+=frame.cells.length;
    if(cells>1000000)throw Error('Preview at most a million result cells at once. Choose fewer queries.');
    const targets=pending.links.filter(link=>link.name===record.name).map(link=>compareQueryTarget(link,frame));
    const errors=frame.cells.reduce((n,v)=>n+Number(v.startsWith('e')),0);
    results.push({record,frame,targets,errors});
  }
  return {currentPreview,pending,plans,snapshots,results};
}
// Adding connections does not refresh or overwrite a single output cell.
// A future user-initiated refresh uses the normal atomic table checks.
function connectQueryFiles(preview,linked=new Set()){
  preview.currentPreview();
  const {pending,plans,results}=preview;
  const destinations=[];
  for(const {targets,frame} of results)for(const {link,problem} of targets){
    if(!linked.has(link.table))continue;
    if(problem)throw Error(problem);
    destinations.push({link,table:unchangedQueryTarget(link,frame)});
  }
  if(destinations.length!==linked.size)throw Error('Review the output tables again.');
  const accepted=new Set(plans.map(c=>c.name));
  const waiting=pending.waiting.filter(c=>!accepted.has(c.name));
  const links=pending.links.filter(l=>!accepted.has(l.name));
  change(()=>{
    const saved=structuredClone(plans);
    (book.transforms??=[]).push(...saved);
    validateTransforms(book);
    for(const {link,table} of destinations){
      table.queryName=link.name;
      if(link.alias)table.queryRangeName=link.alias;
    }
    for(const record of saved)transformDependencies(record.plan,null,record);
    pendingQueryFiles.delete(book);
    book.importWarnings=(book.importWarnings||[]).filter(note=>note!==pending.note);
    if(waiting.length)rememberQueryFiles(book,waiting,links,{add:note=>book.importWarnings.push(note)});
  },true);
  return {connections:plans.length,tables:destinations.length};
}
