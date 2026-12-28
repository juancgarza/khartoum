'use strict';
// Translate plans into a new, closed set of local Excel queries. Each plan
// has to pass both the source checks and the M reader. SQL, remote inputs
// and snapshots of imported files are never converted into connections.
function hasExportQueries(source=book){
  return !!source.transforms?.length||source.sheets.some(s=>s.query?.source==='transform');
}
function powerQueryCandidates(){
  const entries=(book.transforms||[]).map(c=>({name:c.name,plan:c.plan,connection:c,targets:[]}));
  const key=v=>v.toUpperCase();
  const named=new Map(entries.map(item=>[key(item.name),item]));
  for(const {s,t} of queryTableLinks())named.get(key(t.queryName))?.targets.push({s,t});
  for(const s of book.sheets){
    if(s.query?.source!=='transform')continue;
    const base=s.name;
    let name=base;
    for(let i=2;named.has(key(name));i++)name=base+' '+i;
    const item={name,plan:s.query.plan,owner:s,targets:[]};
    entries.push(item);named.set(key(name),item);
  }
  const reserved=new Set((book.names||[]).map(n=>key(n.name)));
  for(const s of book.sheets)for(const t of s.tables||[])reserved.add(key(t.name));
  function chooseName(base){
    let i=1;
    while(reserved.has(key(base+i)))i++;
    reserved.add(key(base+i));return base+i;
  }
  function linkTarget(item){
    if(item.owner){
      const s=item.owner,{width,height}=s.query,range=[0,0,width-1,height-1];
      const columns=seq(width).map(x=>({name:model.getCell(book.sheets.indexOf(s),1,x+1)?.text||''}));
      queryRequire(columns.every(c=>validColumnName(c.name))&&new Set(columns.map(c=>key(c.name))).size===width,'Refresh the linked worksheet headers');
      const t={name:chooseName('QueryResult'),header:true,totals:false,columns,range,style:'TableStyleMedium3',stripes:true};
      // Only the new Excel copy replaces the live sheet output with a
      // query table. Keep all other overlap checks on the source layout.
      checkTableRange({...s,query:null},range);
      item.targets.push({s,t,added:true});
    }
    queryRequire(item.targets.length<=1,'Use one result table per connection');
    const target=item.targets[0];
    if(!target)return;
    const {t,s}=target;
    queryRequire(!s.hidden&&!sheetProtected(s),'Use a visible, unprotected output sheet');
    queryRequire(t.header!==false&&!t.totals&&!t.columns.some(c=>c.formula),'Use a header row and remove totals and calculated columns');
    const [l,top,r,d]=t.range;
    queryRequire(d>top&&r-l+1===t.columns.length,'Refresh the result table to include data rows');
    for(let y=top;y<=d;y++)for(let x=l;x<=r;x++)
      queryRequire(!inputText(s.rows[y]?.[x]??'').startsWith('='),'Keep formulas outside the query result');
    const prior=book.names?.find(n=>n.hidden&&n.scope===book.sheets.indexOf(s)&&n.name===t.queryRangeName&&/^ExternalData_\d+$/i.test(n.name));
    return {...target,rangeName:prior?.name||chooseName('ExternalData_')};
  }
  for(const [i,item] of entries.entries()){
    item.sources=[];item.deps=new Set();
    try{
      queryRequire(i<100,'Use up to 100 Power Query definitions');
      queryRequire(/^[\p{L}\p{N}_][\p{L}\p{M}\p{N}_ ()-]{0,239}$/u.test(item.name)&&
        item.name===item.name.trim()&&!/_x[0-9a-f]{4}_/i.test(item.name),
        'Use a short query name with letters, digits, spaces, parentheses, underscores or hyphens');
      transformDependencies(item.plan,item.owner,item.connection);
      const plan=localQueryPlan(item.plan);
      for(const input of planSources(plan)){
        if(input.kind==='connection'){
          const dep=named.get(key(input.name));
          queryRequire(dep?.connection,'Choose an existing connection');
          item.deps.add(dep);input.name=dep.name;
        }else if(input.kind==='range'||input.kind==='sheet'){
          const area=transformArea(input),s=book.sheets[area.i];
          queryRequire(s&&!s.hidden,'Choose a visible worksheet as input');
          if(area.table){
            queryRequire(area.table.header!==false,'Enable headers on the source table');
            if(area.table.queryName){
              const dep=named.get(key(area.table.queryName));
              queryRequire(dep?.connection,'Reconnect the source table');
              item.deps.add(dep);input.kind='connection';input.name=dep.name;
              delete input.ref;delete input.header;
            }
            continue;
          }
          // Excel.CurrentWorkbook can access tables and workbook names,
          // but has no worksheet-range selector. Keep ordinary ranges
          // explicit in the exported copy only.
          const original=book.names?.find(n=>n.scope==null&&key(n.name)===key(input.ref));
          if(original){input.ref=original.name;continue}
          const name=chooseName('QueryInput');
          const formula=absoluteTableRange(area.range,s.name);
          item.sources.push({name,formula});input.kind='range';input.ref=name;
        }
      }
      const copy={...book,names:[...book.names||[],...item.sources]};
      item.text=writeQuery(plan,copy);
      compileQueryText(item.text,copy);
      item.target=linkTarget(item);
    }catch(e){item.error=e.message||'Unsupported query'}
  }
  // Reject incomplete chains, including indirect references to inputs
  // that cannot be exported. Do not refresh any source while reviewing.
  function supported(item,stack=new Set()){
    if(item.error)return false;
    if(item.ready)return true;
    if(stack.has(item)||stack.size>=32){item.error='Circular or deeply nested query.';return false}
    stack.add(item);
    for(const dep of item.deps)if(!supported(dep,stack)){
      item.error='Needs '+dep.name+' as a supported query.';return false;
    }
    stack.delete(item);item.ready=true;return true;
  }
  for(const item of entries)supported(item);
  return entries;
}
function powerQueryExport(entries,chosen){
  const records=[],tables=new Map(),extras=new Map(),definitions=[],seen=new Set();
  function include(item){
    if(seen.has(item))return;
    queryRequire(item.ready&&!item.error,'Review unsupported queries first');
    seen.add(item);
    for(const dep of item.deps)include(dep);
    const {name,target,text,sources}=item;
    const record={name,text,target,id:records.length+1};
    records.push(record);definitions.push(...sources);
    if(target){
      const {s,t,added,rangeName}=target;
      tables.set(t,record);if(added)extras.set(s,t);
      definitions.push({name:rangeName,scope:book.sheets.indexOf(s),hidden:true,formula:absoluteTableRange(t.range,s.name)});
    }
  }
  for(const item of entries)if(chosen.has(item))include(item);
  queryRequire(records.length,'Choose a local query to export');
  const section='section Section1;\r\n\r\n'+records.map(record=>'shared '+mIdentifier(record.name)+' = '+
    record.text.replace(/\r?\n/g,'\r\n')+';').join('\r\n\r\n')+'\r\n';
  const parsed=readQuerySection(section);
  queryRequire(parsed.length===records.length&&parsed.every((q,i)=>!q.error&&q.name===records[i].name),'Review the generated M section');
  return {section,records,definitions,tables,extras};
}
function exportPowerQueryDialog(){
  const initial=book,revision=storageState.latest,entries=powerQueryCandidates();
  const chosen=new Set(entries.filter(item=>item.ready)),controls=new Map();
  const ui=panel('Excel with Power Query','Download XLSX',()=>{
    if(initial!==book||revision!==storageState.latest)throw Error('The workbook changed. Review the export again.');
    const config=powerQueryExport(entries,chosen),warnings=new Set();
    const bytes=excelBytes(false,warnings,false,config);
    download(book.name+' - Power Query.xlsx',bytes,officeMime(false));
    if(warnings.size)notice([...warnings].join(' '));
  });
  ui.dialog.classList.add('power-export');
  const list=element('div','power-list'),info=element('strong','power-counts');
  info.setAttribute('role','status');
  const view=element('details','power-code'),code=textInput('Generated M section','','textarea');
  code.readOnly=true;code.rows=10;code.spellcheck=false;
  view.append(element('summary','','Inspect generated M'),code);
  function update(){
    ui.message.textContent='';
    const included=new Set();
    function mark(item){
      if(included.has(item))return;
      included.add(item);for(const dep of item.deps)mark(dep);
    }
    for(const item of chosen)mark(item);
    for(const [item,{input,reason}] of controls){
      const need=included.has(item)&&!chosen.has(item);
      input.checked=included.has(item);input.disabled=!!item.error||need;
      reason.hidden=!need;
    }
    const total=included.size,tables=[...included].filter(c=>c.target).length;
    const ranges=[...included].reduce((n,c)=>n+c.sources.length,0);
    info.textContent=total+' of '+entries.length+(entries.length===1?' query':' queries')+' · '+cleanupLabel(tables,'result table')+
      (ranges?' · '+cleanupLabel(ranges,'fixed range'):'');
    ui.ok.disabled=!total;view.hidden=!total;
    code.value='';
    if(total){
      try{code.value=powerQueryExport(entries,chosen).section}
      catch(e){ui.ok.disabled=true;ui.message.textContent=e.message}
    }
  }
  for(const item of entries){
    const box=checkBox(item.name),card=element('div','power-item');
    const to=item.target,reason=element('small','','Required by another selection');
    const summary=item.error?'Skipped · '+item.error:to?to.s.name+' · '+to.t.name+(to.added?' · New table in the copy':''):'Connection only';
    card.append(box.row,element('small','',summary),reason);
    if(item.ready&&item.sources.length)card.append(element('small','','Fixed input · '+item.sources.map(s=>s.formula).join(', ')));
    box.el.onchange=()=>{if(box.el.checked)chosen.add(item);else chosen.delete(item);update()};
    controls.set(item,{input:box.el,reason});list.append(card);
  }
  ui.content.append(element('p','','Include local Power Query definitions and their inputs in a new workbook. Refresh on open is off. Excel may ask for permission when you refresh.'),
    info,list,view,element('small','','The copy includes all worksheets and saved results. Unselected queries and unsupported sources lose their refresh instructions. Inspect the code and use Refresh All on a copy in Excel.'));
  if(fileQueryInputs().length){
    const prepare=action('Make inputs editable…',()=>editableInputsDialog(ui,exportPowerQueryDialog),'outline','Table2');
    ui.content.insertBefore(prepare,list);
  }
  update();ui.open();
}
