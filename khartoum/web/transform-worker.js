"use strict";
// Each evaluation has an isolated Blood runtime. Stopping the worker leaves
// the live workbook and any previously loaded result untouched.
function transformWorker(invoke){
  self.onmessage=({data})=>{
    try{
      const runtime=new WebAssembly.Instance(data.module,{env:{kh_sheet_request(){throw Error('No commands in a custom column.')}}}).exports;
      runtime.__wasm_call_ctors();
      const {memory,blood_alloc,blood_free,transform_data,flash_fill,import_text}=runtime;
      const calculate_workbook=data.operation==='analysis'?runtime.analyze_data:data.operation==='profile'?runtime.profile_data:
        data.operation==='text'?import_text:data.operation===true?flash_fill:transform_data;
      const result=invoke({memory,blood_alloc,blood_free,calculate_workbook},data.source,data.now);
      self.postMessage({result:JSON.parse(result)});
    }catch(e){self.postMessage({error:e.message||String(e)})}
  };
}
async function transformInWorker(input,signal,now,operation=false){
  const name=operation==='analysis'?'Analyze Data':operation==='profile'?'Column profile':operation==='text'?'Text import':operation?'Flash Fill':'Query';
  const source=JSON.stringify(input);
  if(new TextEncoder().encode(source).length>32*1024*1024)throw Error('Keep the input below 32 MiB.');
  const code='('+transformWorker.toString()+')('+runBloodWorkbook.toString()+')';
  const url=URL.createObjectURL(new Blob([code],{type:'text/javascript'}));
  let worker,timer,stop;
  try{
    if(signal?.aborted)throw Error(name+' canceled.');
    worker=new Worker(url);
    return await new Promise((resolve,reject)=>{
      stop=()=>reject(Error(name+' canceled.'));
      timer=setTimeout(()=>reject(Error(name+' exceeded 45 seconds. Use fewer rows or columns.')),45000);
      signal?.addEventListener('abort',stop,{once:true});
      worker.onerror=e=>reject(Error(e.message||name+' stopped.'));
      worker.onmessage=({data})=>data.error?reject(Error(data.error)):resolve(data.result);
      worker.postMessage({module:worksheetModule,source,now,operation});
    });
  }finally{
    clearTimeout(timer);signal?.removeEventListener('abort',stop);
    worker?.terminate();URL.revokeObjectURL(url);
  }
}
function transformSlice(result,area,header){
  const f=result.frame||transformFromSQL(result),[l,t,r,d]=area;
  const {rows,cols}=transformShape(f);
  if(r>=cols||t>rows)throw Error('An earlier query no longer returns the requested columns or header row.');
  const value=(x,y)=>y?f.cells[(y-1)*cols+x]??'':'s'+f.columns[x];
  const columns=transformColumns(seq(r-l+1).map(j=>header?transformText(value(l+j,t)):'Column'+(j+1)));
  const cells=[];
  for(let y=t+Number(header);y<=d;y++)for(let x=l;x<=r;x++)cells.push(value(x,y));
  return {columns,cells};
}
function transformationSession({signal,dependency,owner,records=book.transforms,workbookOnly=false,now=Date.now()/86400000+25569,dayFirst=book.dateOrder==='DMY'}={}){
  const connections=new Map(),initial=book,revision=storageState.latest;
  function currentRevision(){
    if(signal?.aborted)throw Error('Query canceled.');
    if(book!==initial||revision!==storageState.latest)throw Error('The workbook changed. Preview the query again.');
  }
  async function source(input,path=new Set()){
    currentRevision();
    validTransformSource(input);
    if(workbookOnly&&!['range','sheet','connection','series'].includes(input.kind))throw Error('Use only local worksheet inputs.');
    if(input.kind==='range'||input.kind==='sheet'){
      const area=transformArea(input),s=book.sheets[area.i];
      if(s.hidden)throw Error('Unhide the input worksheet before refreshing the query.');
      if(s===owner||area.table&&area.table===owner)throw Error('A query cannot read its own result.');
      if(dependency&&area.table?.queryName){
        const update=await dependency(area.table);
        if(update)return update.frame;
      }
      if(dependency&&s.query&&!area.headings){
        const updated=await dependency(s);
        if(updated){
          if(input.kind==='sheet'&&input.header!==false)return updated.frame||transformFromSQL(updated);
          const [l,t,r,d]=area.range;
          if(l<s.query.width&&t<s.query.height){
            if(r>=s.query.width||d>=s.query.height)throw Error('Use the linked data or an independent range as a source.');
            return transformSlice(updated,area.range,input.header!==false);
          }
        }
      }
      return transformFromRange(input,area);
    }
    if(input.kind==='file')return input.frame;
    if(input.kind==='series'){
      const {series,start,count,delta,name}=input;
      const frame={columns:[name],cells:[]};
      const step=transformRecord({op:'sequence',mode:series,count,args:[String(start),String(delta)]});
      const output=await transformInWorker({inputs:[frame],steps:[step],day_first:dayFirst},signal,now);
      currentRevision();return output;
    }
    if(input.kind==='connection'){
      const record=records?.find(item=>item.name.toUpperCase()===input.name.toUpperCase());
      if(!record)throw Error('Query not found · '+input.name);
      if(path.has(record)||path.size>=32)throw Error('Circular or overly deep query dependency · '+input.name);
      if(connections.has(record))return connections.get(record);
      const result=await run(record.plan,new Set([...path,record]));
      connections.set(record,result);
      return result;
    }
    const result=await databaseCall(input.kind,'query',sqlRequest(input.sql),signal);
    currentRevision();
    return transformFromSQL(result);
  }
  async function run(plan,path=new Set()){
    currentRevision();validTransform(plan);
    const inputs=[await source(plan.source,path)],steps=[];
    let cells=inputs[0].cells.length;
    for(const step of plan.steps){
      let index=0;
      if(step.other&&step.other.kind!=='current'){
        index=inputs.length;inputs.push(await source(step.other,path));cells+=inputs[index].cells.length;
        if(cells>1000000)throw Error('Use up to a million input cells across all sources.');
      }
      steps.push(transformRecord(step,index));
    }
    const result=await transformInWorker({inputs,steps,day_first:dayFirst},signal,now);
    currentRevision();
    return result;
  }
  return {source,run,currentRevision};
}
// One refresh operation uses a single snapshot. Downstream transforms see
// the prepared upstream result even when tabs have been rearranged. Only
// after every dependency has succeeded is an undoable transaction opened.
async function prepareQueryUpdates(selected,credentials,status){
  const signal=status?.signal;
  const updates=new Map(),visiting=new Set(),targets=new Set(selected),initial=book,revision=storageState.latest;
  const now=Date.now()/86400000+25569;
  async function prepare(s){
    if(signal?.aborted)throw Error('Refresh canceled.');
    if(!targets.has(s))return;
    if(visiting.has(s))throw Error('Circular query dependency · '+s.name);
    if(updates.has(s))return updates.get(s);
    const record=s.queryName&&queryConnection(s);
    const link=record?{source:'transform',plan:record.plan}:s.query;
    if(!record)validQuery(link);
    visiting.add(s);status?.update(s,updates.size);
    let result;
    if(link.source==='transform'){
      const session=transformationSession({owner:s,dependency:prepare,now,signal});
      result=transformResult(await session.run(link.plan));
    }else{
      result=await databaseCall(link.source,'query',sqlRequest(link.sql),signal,{dataset:link.dataset,credentials});
    }
    if(result.truncated)throw Error('Query exceeded 50,000 rows. Use a LIMIT before refreshing.');
    const changed=record?record.plan!==link.plan||tableByName(s.name)?.table!==s:!book.sheets.includes(s)||link!==s.query;
    if(book!==initial||storageState.latest!==revision||changed)throw Error('The workbook changed while refreshing. Try again.');
    visiting.delete(s);
    updates.set(s,result);
    if(visiting.size)status?.update([...visiting].at(-1),updates.size);
    return result;
  }
  for(const s of selected)await prepare(s);
  return updates;
}
