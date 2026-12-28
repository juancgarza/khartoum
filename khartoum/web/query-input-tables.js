"use strict";
// Exposing the unfiltered input is an explicit workbook edit, separate
// from exporting a file. Include primary sources and both sides of joins.
function fileQueryInputs(){
  const seen=new Set(),list=[];
  for(const {source,owner,connection} of transformSources()){
    if(owner?.hidden||source.kind!=='file'||seen.has(source))continue;
    const plan=owner?.query.plan||connection.plan;
    const step=plan.steps.findIndex(s=>s.other===source);
    const label=step<0?'Source':'Step '+(step+1)+' · '+transformActions[plan.steps[step].op];
    const title=owner?'Worksheet '+owner.name:'Connection '+connection.name;
    seen.add(source);
    list.push({source,owner,plan,title:title+' · '+label});
  }
  return list;
}
function checkInputTable(frame,source){
  const loaded=transformFromRange(source);
  function equivalent(a,b){
    if(a===b)return true;
    if(!a||a[0]!==b?.[0]||!/[ndt]/.test(a[0]))return false;
    const x=+a.slice(1),y=+b.slice(1);
    return Math.abs(x-y)<=8*Number.EPSILON*Math.max(1,Math.abs(x),Math.abs(y));
  }
  if(loaded.cells.length!==frame.cells.length||loaded.columns.length!==frame.columns.length||
    loaded.columns.some((c,i)=>c!==frame.columns[i])||loaded.cells.some((v,i)=>!equivalent(v,frame.cells[i])))
    throw Error('The worksheet would change a value or data type. The file snapshot is still in use.');
}
function createQueryInputTables(inputs){
  if(!inputs.length)throw Error('Select a file input.');
  if(book.structure?.lockStructure)throw Error('Unprotect the workbook structure before adding input sheets.');
  if(book.sheets.length+inputs.length>maxSheets)throw Error('Use up to '+maxSheets+' worksheets in this workbook.');
  const available=new Set(fileQueryInputs().map(e=>e.source)),used=new Set();
  for(const {source,name,owner} of inputs){
    if(!available.delete(source))throw Error('Review the current file inputs again.');
    if(owner)requireUnprotected(owner);
    validateTableName(name);
    if(used.has(name.toUpperCase()))throw Error('Give each table a unique name.');
    used.add(name.toUpperCase());
  }
  const results=[];
  change(()=>{
    for(const {source,plan,name} of inputs){
      const {frame}=source;
      const s=queryTableSheet(uniqueName(name),name,transformResult(frame));
      book.sheets.push(s);
      for(const key of Object.keys(source))delete source[key];
      Object.assign(source,{kind:'range',ref:name+'[#All]'});
      validTransform(plan);
      results.push({frame,source,tab:s.name});
    }
  },false,null,()=>{
    for(const {frame,source} of results)checkInputTable(frame,source);
  });
  return results.map(r=>r.tab);
}
function editableInputsDialog(parent,after){
  const initial=book,revision=storageState.latest;
  const entries=fileQueryInputs(),controls=[];
  const ui=panel('Make inputs editable','Create tables',()=>{
    if(initial!==book||revision!==storageState.latest)throw Error('The workbook changed. Review the file inputs again.');
    const selected=controls.filter(c=>c.include.checked).map(c=>({...c.entry,name:c.input.value.trim()}));
    const tabs=createQueryInputTables(selected);
    parent.dialog.close();
    notice('Added '+tabs.join(', ')+' · Edit the inputs, then Refresh All');
    after?.();
  });
  ui.dialog.classList.add('query-manager','query-input-tables');
  ui.content.append(element('p','','Each selected file snapshot becomes a visible worksheet table. This exposes all its rows and columns, including data your steps remove. Queries will read the table instead of the snapshot.'));
  const taken=new Set(),update=()=>{
    ui.ok.disabled=!controls.some(c=>c.include.checked);
    for(const c of controls)c.input.disabled=!c.include.checked;
  };
  for(const [i,entry] of entries.entries()){
    const {frame,name}=entry.source,{rows,cols}=transformShape(frame);
    const box=element('div','query-file-card'),include=checkBox(entry.title);
    const info=element('small','',name+' · '+rows.toLocaleString()+' rows · '+cols+' columns');
    const inspect=element('details'),summary=element('summary','','Review columns and first rows');
    inspect.append(summary);
    inspect.ontoggle=()=>{
      if(!inspect.open||inspect.childElementCount>1)return;
      inspect.append(filePreview(frame));
    };
    const next=newTableName('SourceData',taken);
    taken.add(next.toUpperCase());
    const input=textInput('Table name '+(i+1),next);input.maxLength=255;
    include.el.onchange=update;
    box.append(include.row,info,inspect,labelled('Table name',[input]));
    ui.content.append(box);controls.push({entry,input,include:include.el});
  }
  ui.content.append(element('small','','Save an Excel copy with Power Query to share supported steps. Other external inputs or unsupported steps can still prevent Excel refresh.'));
  update();ui.open(controls[0]?.include);
}
