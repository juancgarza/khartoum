'use strict';
function versionKeyLabel(source,row,full=false){
  const parts=source.info.keys.map((key,j)=>{
    const raw=revisionCell(source,row,j);
    let display=!raw?'(blank)':raw==='s'?'""':transformText(raw);
    if(raw.startsWith('s')&&(/^\s|\s$/.test(display)||numeric(display)||/^(true|false)$/i.test(display)))display=JSON.stringify(display);
    return full?key+' = '+display:agentText(display,85);
  });
  return parts.join(' · ');
}
function versionGroupLabel(data,g,full=false){
  return g.after.length?versionKeyLabel(data.after,g.after[0],full):versionKeyLabel(data.before,g.before[0],full);
}
function versionPosition(source,row,column){
  return {i:source.i,x:source.indices[column],y:source.rows[row-1]};
}
function earlierVersion(state,read){
  return state.source?withRevision(state.source,read):read();
}
function versionCorrection(state,g,j){
  const {data:{before,after},args}=state;
  agentRequire(g.status==='changed'&&g.values.includes(j)&&args.after.table,'Select a changed input in a named table.');
  const {table,fields}=args.after,offset=after.info.keys.length,pos=offset+j-1;
  const keys=after.info.keys.map((field,i)=>{
    const raw=revisionCell(after,g.after[0],i),prefix=raw[0],value=raw.slice(1);
    agentRequire('snb'.includes(prefix)||prefix==='d'&&Number.isInteger(+value),'Use text, numbers, logical values or whole dates for the ID.');
    const equals=prefix==='s'?value:prefix==='n'?+value:prefix==='b'?value==='1':{date:transformText(raw)};
    return {field,equals};
  });
  const point=versionPosition(after,g.after[0],pos);
  const input=agentAddress(point.i,point.x,point.y),prior=versionPosition(before,g.before[0],pos);
  const raw=revisionCell(before,g.before[0],pos);
  agentRequire(/^[nb]/.test(raw)&&raw[0]===revisionCell(after,g.after[0],pos)[0],
    'Only corrections to numeric and logical inputs of the same type are available.');
  const value=raw[0]==='b'?raw==='b1':+raw.slice(1);
  agentInput(agentScope(),input,value);
  // An old formula result, array child or query output must never be
  // offered as a literal replacement for an editable input.
  earlierVersion(state,()=>agentInput(agentScope(),agentAddress(prior.i,prior.x,prior.y),value));
  const epoch=excelOffset(!!book.date1904);
  const checks=earlierVersion(state,()=>fields.map((field,i)=>{
    const cell=agentValue(versionPosition(before,g.before[0],offset+i));
    const typed=revisionCell(before,g.before[0],offset+i);
    if(typed.startsWith('d'))cell.value=Number(typed.slice(1))-epoch;
    return {field,...cell};
  }));
  const check=agentRecordCapture(table,keys,checks);
  const watch=g.values.filter(p=>p!==j).map(p=>fields[p-1]).slice(0,8);
  if(!watch.length)watch.push(fields[j-1]);
  return {request:{table,keys,input:fields[j-1],value,watch},check};
}
function versionResults({view,session,state,again,check,draft,run,mode,note,subtitle,jump,bottom,message,showReview}){
  const {data,args}=state,{summary:s,groups,before,after}=data;
  const pageSize=9;
  const edit=action('Edit comparison',()=>{state.data=null;again()},'outline','Pencil');
  const recipe={format:session.recipes.format,steps:[{tool:'compare_records',args}]};
  const save=run('Save recipe',()=>{
    check();session.recipes.validate(recipe);
    download('Compare records.khrecipe.json',JSON.stringify(recipe,null,2)+'\n','application/json');
  },'outline','FileDown');
  const existing=draft.steps||[];
  const load=run(existing.length?'Add to recipe':'Open in recipes',()=>{
    check();
    const steps=agentDraftSteps(session,{...recipe,steps:[...existing,...recipe.steps]});
    if(state.source){
      const file=state.source.file??=new File([serializeBook(state.source.workbook)],state.source.label+'.khartoum');
      agentRequire(agentFileSpec(file),'This reference is too large to reuse in a recipe. Save the comparison separately.');
      agentRequire(!agentNeedsBaseline(existing)||!draft.baselineFile||draft.baselineFile===file,
        'This recipe already has a different baseline. Save this comparison separately or remove that step first.');
      draft.baselineFile=file;
    }
    draft.steps=steps;
    draft.result=null;
    mode('recipes');
  },'outline','ListRestart');
  const include=checkBox('Include IDs and values in Excel',state.include);
  include.el.onchange=()=>state.include=include.el.checked;
  const exportReport=run('Excel report',()=>{
    check();
    const report=versionReport(data,!!state.include);
    download('Record changes.xlsx',snapshotReportBytes(report),officeMime(false));
  },'primary','FileDown');
  const title=group(subtitle('Compare records'),element('div','grow'),edit);
  const meta=element('div','vr-source-label',
    (state.source?.label||before.info.source)+'  →  '+(state.source?book.name:after.info.source)+
    '   ·   '+after.info.keys.join(' + ')+'   ·   '+(s.formulas?'Values and formulas':'Values only')+
    (s.tolerance?'   ·   Tolerance '+s.tolerance:''));
  const counts=element('div','vr-counts');counts.setAttribute('role','status');
  for(const [value,caption] of [[s.passed+' / '+s.checked,'Records match'],[s.moved,'Moved'],[s.cells,'Changed cells'],[s.failed,'To review']]){
    const stat=element('div');
    stat.append(element('b',caption==='To review'&&s.failed?'aw-error':'',value),element('span','',caption));
    counts.append(stat);
  }
  const options=[['issues','Needs review · '+s.failed],['all','All records · '+s.checked],['moved','Moved · '+s.moved],
    ...Object.keys(revisionLabels).filter(k=>s.counts[k]).map(k=>[k,revisionLabels[k]+' · '+s.counts[k]])];
  const status=selectInput('Record status',options,state.filter);
  const search=textInput('Find ID',state.search,'search');
  const filters=group(status,search);filters.classList.add('vr-filters');
  const body=element('div','vr-body'),list=element('div','vr-list'),right=element('div','vr-detail');
  const prev=action('Previous',()=>page(-1),'outline','ChevronLeft');
  const next=action('Next',()=>page(1),'outline','ChevronRight');
  const pageCount=element('span','aw-hint');
  const pages=group(prev,pageCount,next);pages.classList.add('vr-pages');
  const left=element('div','vr-index');
  left.append(filters,list,pages);body.append(left,right);
  const sharing=element('div','vr-sharing');sharing.append(include.row,
    element('span','aw-hint','Report includes table names and addresses. Formula text stays here.'));
  view.append(title,meta,counts,body,sharing);
  bottom('A sort alone passes. Recipes store field names and rules.',load,save,exportReport);
  let filtered=[],buttons;
  function member(g,key){
    const side=data[key],row=g[key][0];
    if(!row)return '—';
    return 'Row '+(side.rows[row-1]+1);
  }
  function show(index){
    check();
    right.replaceChildren();right.scrollTop=0;message.textContent='';state.selected=index;
    for(const [n,button] of buttons)button.setAttribute('aria-pressed',String(n===index));
    if(index==null){
      right.append(note('No records match these filters.'));return;
    }
    const g=groups[index];
    const title=element('h3','',versionGroupLabel(data,g,true));title.dir='auto';
    title.setAttribute('aria-live','polite');
    right.append(title,element('div','vr-change',revisionLabels[g.status]+' · '+member(g,'before')+' → '+member(g,'after')));
    if(g.status==='duplicate'||g.status==='invalid_key'){
      right.append(note(g.status==='duplicate'?'More than one row has this ID. Add another key before comparing these records.':
        'Part '+g.bad_key+' of this ID is missing or contains an error. This row has no match.'));
      for(const key of ['before','after']){
        const side=data[key],members=g[key];
        if(!members.length)continue;
        const box=element('div','aw-choice');
        box.append(element('small','aw-hint',(key==='before'?'Earlier':'Current')+' · '+members.length));
        for(const row of members.slice(0,20)){
          const address=revisionAddress(side,row);
          box.append(key==='before'&&s.attached?element('span','aw-hint',address):jump(address));
        }
        if(members.length>20)box.append(element('span','aw-hint','+'+(members.length-20)+' more'));
        right.append(box);
      }
      return;
    }
    const offset=after.info.keys.length;
    const rows=after.info.fields.map((field,i)=>{
      const position=offset+i,changed=g.values.includes(i+1),formula=g.formulas.includes(i+1);
      const label=element('div','vr-field',field);
      if(field!==before.info.fields[i])label.append(element('small','','Was '+before.info.fields[i]));
      if(formula)label.append(element('small','aw-error','Formula changed'));
      const earlier=g.before.length?earlierVersion(state,()=>agentValue(versionPosition(before,g.before[0],position))):null;
      const latest=g.after.length?agentValue(versionPosition(after,g.after[0],position)):null;
      const sameLabel=changed&&agentDisplay(earlier)===agentDisplay(latest);
      const differentType=changed&&revisionCell(before,g.before[0],position)[0]!==revisionCell(after,g.after[0],position)[0];
      const cell=(source,key)=>{
        const row=g[key][0];
        if(!row)return '—';
        const address=revisionAddress(source,row,position);
        const v=key==='before'?earlier:latest;
        const line=element('div','vr-value');
        const amount=agentCellLabel(v);amount.dir='auto';
        if(changed&&key==='after')amount.classList.add('aw-changed');
        line.append(amount,key==='before'&&s.attached?element('span','aw-hint',address):jump(address));
        if(v.clipped||differentType||sameLabel){
          const raw=revisionCell(source,row,position);
          const kind=revisionDataType(raw);
          const exact=raw.startsWith('s')?JSON.stringify(raw.slice(1)):raw.slice(1);
          line.append(element('small','vr-raw',kind+' · '+agentText(exact,250)));
        }
        if(formula)line.append(element('code','vr-formula',source.original[revisionIndex(source,row,position)]||'No formula'));
        return line;
      };
      return {changed:changed||formula,cells:[label,cell(before,'before'),cell(after,'after')]};
    }).sort((a,b)=>Number(b.changed)-Number(a.changed));
    const table=agentResultTable('Record fields',['Field','Earlier','Current'],rows.map(row=>row.cells));
    const trs=table.querySelectorAll('tbody tr');
    rows.forEach((entry,i)=>{if(entry.changed)trs[i].classList.add('vr-diff')});
    if(g.status==='changed'&&args.after.table){
      const actions=element('div','vr-fixes');
      for(const j of g.values){
        let proposed;
        try{proposed=versionCorrection(state,g,j)}catch{continue}
        const {request,check:step}=proposed;
        actions.append(run('Review restoring '+request.input,()=>{
          check();
          const preview=session.call('preview_record',request);
          showReview(preview.proposal,{format:session.recipes.format,steps:[step]});
        },'outline','ListChecks'));
      }
      if(actions.childNodes.length){
        actions.append(note('Check all compared values before applying.'));
        right.append(actions);
      }
    }
    right.append(table);
  }
  function page(delta){
    state.page+=delta;state.selected=null;draw();
  }
  function draw(){
    list.replaceChildren();buttons=new Map();
    const start=state.page*pageSize,visible=filtered.slice(start,start+pageSize);
    for(const i of visible){
      const g=groups[i],label=versionGroupLabel(data,g);
      const button=action('',()=>show(i),'vr-item');
      button.setAttribute('aria-label',revisionLabels[g.status]+' · '+label+' · Group '+(i+1));
      button.append(element('span','',label),element('small','',revisionLabels[g.status]));
      button.dataset.status=g.status;buttons.set(i,button);list.append(button);
    }
    pageCount.textContent=(visible.length?(start+1)+'–'+(start+visible.length):'0')+' of '+filtered.length;
    pages.hidden=filtered.length<=pageSize;
    prev.disabled=!start;next.disabled=start+visible.length>=filtered.length;
    show(visible.includes(state.selected)?state.selected:visible[0]);
  }
  function filter(clear=true){
    if(clear){state.page=0;state.selected=null}
    state.search=search.value;state.filter=status.value;
    const query=state.search.toLowerCase();
    filtered=[];
    groups.forEach((g,i)=>{
      if(revisionChosen(g,state.filter)&&(!query||versionGroupLabel(data,g,true).toLowerCase().includes(query)))filtered.push(i);
    });
    draw();
  }
  list.onkeydown=event=>{
    if(event.altKey||event.metaKey||event.ctrlKey||event.shiftKey)return;
    const keys=Array.from(buttons.keys()),pos=keys.indexOf(state.selected);
    const target=({ArrowDown:pos+1,ArrowUp:pos-1,Home:0,End:keys.length-1})[event.key];
    if(target===undefined||!keys.length)return;
    event.preventDefault();
    const index=keys[Math.max(0,Math.min(keys.length-1,target))];
    buttons.get(index).focus();show(index);
  };
  status.onchange=()=>filter();search.oninput=()=>filter();
  filter(false);
}
