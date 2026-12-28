'use strict';
// The operator chooses the two versions and approves how to pair their
// columns. A saved recipe carries these mappings, never the source file.
function revisionChoices(scope){
  const result=[];
  for(const i of scope.tabs())for(const t of book.sheets[i].tables||[]){
    const [l,top,r]=t.range;
    if(!scope.visibleRange(auditId(i,l,top),auditId(i,r,top)))continue;
    result.push({name:t.name,label:t.name+' · '+book.sheets[i].name,current:i===book.index&&tableAt()===t});
  }
  return result;
}
function revisionRange(scope){
  const sheet=book.sheets[book.index].name;
  const used=agentOverview(scope,{sheet}).items[0].used;
  return quoteSheet(sheet)+'!'+(used||'A1:B2');
}
function agentVersionPanel({view,session,scope,draft,run,mode,note,subtitle,jump,bottom,message,showReview,active}){
  const current=revisionChoices(scope);
  const state=draft.versions??={source:null,after:current.find(t=>t.current)?.name||current[0]?.name||'',
    range:rect()[1]!==rect()[3]?quoteSheet(book.sheets[book.index].name)+'!'+selectionAddress(rect()):null};
  const again=()=>mode('versions');
  const check=()=>{
    agentRequire(active()&&book===state.owner&&model===state.calc&&state.time===model.lastCalculation,
      'This comparison is no longer current. Start again with the open file.');
  };
  if(!state.owner){
    state.owner=book;state.calc=model;state.time=model.lastCalculation;
    if(draft.earlier){
      state.source={...revisionWorkbook(draft.earlier.workbook),label:draft.earlier.label,file:draft.earlier.file};
      delete draft.earlier;
    }
  }
  if(state.data){
    versionResults({view,session,state,again,check,draft,run,mode,note,subtitle,jump,bottom,message,showReview});
    return;
  }
  const panel=element('div','vr-setup'),mapping=element('div','vr-map');
  const description=note('Match rows by a stable ID. A sort alone will leave every record unchanged.');
  const compare=run('Compare records',calculate,'primary','ArrowRightLeft');
  const back=action('Back to inspect',()=>mode('inspect'),'outline','ArrowLeft');
  const picker=element('input');picker.type='file';picker.hidden=true;picker.accept='.xlsx,.khartoum';
  picker.setAttribute('aria-label','Earlier workbook');
  const choose=action(state.source?'Change file…':'Choose earlier file…',()=>picker.click(),'outline','FileUp');
  picker.onchange=async()=>{
    const file=picker.files[0];picker.value='';if(!file)return;
    choose.disabled=true;compare.disabled=true;message.textContent='';
    try{
      const loaded=await agentBaselineRead(file);
      if(!active())return;
      check();
      state.source={...loaded,label:file.name,file};selectSource();
    }catch(error){if(active())message.textContent=error.message}
    finally{choose.disabled=false;compare.disabled=!links.length}
  };
  function selectSource(){
    for(const key of ['before','previousRange','map'])delete state[key];
    again();
  }
  function earlier(read){
    return state.source?withRevision(state.source,()=>read(agentScope())):read(scope);
  }
  const prior=earlier(revisionChoices);
  if(state.before==null){
    const preferred=state.source?prior.find(item=>item.name.toLowerCase()===state.after.toLowerCase())||prior[0]:
      null;
    state.before=preferred?.name??(state.source?'':'-');
  }
  const label=state.source?.label||book.name;
  const previous=selectInput('Earlier table',[
    ...(!state.source?[['-','Choose a file or another table']]:[]),
    ...prior.map(item=>[item.name,item.label]),['','Range with headings…']],state.before);
  const latest=selectInput('Current table',[...current.map(item=>[item.name,item.label]),['','Range with headings…']],state.after);
  const ranges=element('div','vr-ranges');
  const previousRange=textInput('Earlier range',state.previousRange||'');
  const latestRange=textInput('Current range',state.range||'');
  const title=group(subtitle('Compare records'),element('div','grow'),picker,choose);
  title.classList.add('vr-top');
  if(!state.source&&current.some(t=>t.name==='BoxOffice')&&/^Matinee(?:$|[ -])/i.test(book.name)){
    title.append(action('Use original Matinee',()=>{
      state.source={...revisionWorkbook(validateWorkbook(decodeBook(matineeWorkbook()))),label:'Original Matinee'};
      selectSource();
    },'outline','FileClock'));
  }
  if(state.source)title.append(action('Remove file',()=>{state.source=null;selectSource()},'outline','X'));
  const versions=element('div','vr-sources');
  versions.append(agentField('Before · '+label,previous),agentField('Current · '+book.name,latest));
  const types=checkBox('Compare relative formulas too',state.formulas||false);
  const tolerance=textInput('Numeric tolerance',String(state.tolerance??0));
  tolerance.inputMode='decimal';
  const options=group(types.row,element('div','grow'),agentField('Numeric tolerance',tolerance));options.classList.add('vr-options');
  const metadata=element('p','aw-hint');
  metadata.setAttribute('role','status');
  panel.append(title,description,versions,ranges,metadata,mapping,options);
  view.append(panel);
  const specs=()=>[previous.value?{table:previous.value}:{range:previousRange.value.trim()},
    latest.value?{table:latest.value}:{range:latestRange.value.trim()}];
  let links=[];
  function reset(){
    links=[];state.map=null;message.textContent='';mapping.replaceChildren();
    compare.disabled=true;metadata.textContent='';options.hidden=true;
  }
  function select(restore=false){
    const saved=restore===true?state.map:null;
    reset();state.map=saved;
    state.before=previous.value;state.after=latest.value;ranges.replaceChildren();
    if(!state.before){
      if(!previousRange.value)previousRange.value=earlier(revisionRange);
      ranges.append(agentField('Earlier range with headings',previousRange));
    }
    if(!state.after){
      if(!latestRange.value)latestRange.value=revisionRange(scope);
      ranges.append(agentField('Current range with headings',latestRange));
    }
    if(ranges.childNodes.length){
      const load=run('Read headings',loadMap,'outline','ListRestart');
      ranges.append(load);
    }
    if(state.before==='-'){
      metadata.textContent='Choose an earlier .xlsx or .khartoum workbook. You can also compare two tables here.';
      return;
    }
    try{loadMap()}catch(e){message.textContent=e.message}
  }
  function loadMap(){
    const [left,right]=specs();
    agentRequire(!(!state.source&&left.table&&right.table===left.table),'Choose a different earlier table or open an earlier file.');
    const inspect=(s,spec)=>{
      const {input,rows}=agentTableSource(s,spec);
      return {names:input.columns,rows:rows.length};
    };
    const before=earlier(s=>inspect(s,left)),after=inspect(scope,right);
    const suggested=agentRecordDefaultKey(after.names);
    const columns=element('div','vr-columns');
    columns.append(element('span','','Earlier heading'),element('span','','Current heading'),element('span','','Compare as'));
    mapping.replaceChildren(columns);options.hidden=false;
    links=after.names.map((name,i)=>{
      let matched;
      try{matched=analysisField(before.names,name)}catch{}
      const previous=state.map?.[i];
      const origin=selectInput('Earlier field for '+name,[['','Choose…'],...before.names],previous?.origin??matched??'');
      const role=selectInput('Role for '+name,[['key','Key'],['field','Value'],['omit','Ignore']],
        previous?.role??(!matched?'omit':name===suggested?'key':'field'));
      const label=element('span','vr-heading',name);label.title=name;
      const line=element('div','vr-columns');line.append(origin,label,role);mapping.append(line);
      const update=()=>{
        line.dataset.role=role.value;
        const present=links.filter(c=>c.role.value!=='omit');
        const ids=present.filter(c=>c.role.value==='key').length;
        metadata.textContent=before.rows+' earlier row'+(before.rows===1?'':'s')+' → '+after.rows+' current row'+(after.rows===1?'':'s')+' · '+ids+' key field'+(ids===1?'':'s')+
          ' · '+(present.length-ids)+' values · '+(before.names.length-new Set(present.map(c=>c.origin.value).filter(Boolean)).size)+
          ' earlier fields unused';
        compare.disabled=false;
      };
      role.onchange=update;origin.onchange=()=>{if(origin.value&&role.value==='omit')role.value='field';update()};
      line.dataset.role=role.value;
      return {role,origin,name,update};
    });
    links[0]?.update();message.textContent='';
    state.previousRange=previousRange.value;state.range=latestRange.value;
  }
  function calculate(){
    check();
    const [before,after]=specs(),map=links.map(c=>({origin:c.origin.value,role:c.role.value,name:c.name}));
    const keys=map.filter(c=>c.role==='key'),fields=map.filter(c=>c.role==='field');
    agentRequire(keys.length>=1&&keys.length<=4&&fields.length,'Choose one to four keys and at least one value to compare.');
    agentRequire([...keys,...fields].every(c=>c.origin),'Choose an earlier heading for each key and value.');
    const project=(spec,side)=>({...spec,keys:keys.map(c=>c[side]),fields:fields.map(c=>c[side])});
    const limit=agentNumber(tolerance.value);
    agentRequire(limit>=0,'Choose a nonnegative tolerance.');
    const args={before:project(before,'origin'),after:project(after,'name'),attached:!!state.source,formulas:types.el.checked,tolerance:limit};
    agentRequire(agentCheck(agentContracts.compare_records.inputSchema,args),'Check the selected columns and ranges.');
    validateRevision(args);
    const get=spec=>revisionSource(agentScope({formulas:args.formulas}),spec,args.formulas);
    const left=earlier(()=>get(args.before)),right=get(args.after);
    const data=revisionCompare(left,right,args);
    Object.assign(state,{data,args,map,formulas:args.formulas,tolerance:limit,filter:data.summary.failed?'issues':'all',
      selected:null,page:0,search:'',include:false});
    again();
  }
  previous.onchange=latest.onchange=select;
  previousRange.oninput=latestRange.oninput=reset;
  select(true);
  bottom('All rows must be visible. Only paired columns are compared.',back,compare);
}
