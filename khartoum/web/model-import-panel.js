"use strict";
function importModelPanel(){
  let catalog,state=[],index=0,generation=0,reports=[];
  const report=selectInput('Rebuild saved report',[]),reportNote=element('small');
  const reportChoice=()=>connect.el.checked&&report.value!==''?reports[+report.value]:null;
  const reportBox=group(labelled('Rebuild saved report',[report]),reportNote);
  reportBox.classList.add('storage-report');
  const dialog=panel('Import model tables','Import',()=>{
    const plan=storagePlan(catalog,state,primary.value,connect.el.checked,reportChoice());
    importStorage(catalog,plan);
  });
  dialog.dialog.classList.add('model-import');
  const file=element('input');file.type='file';file.accept=officeXMLPicker;file.setAttribute('aria-label','Excel workbook');
  const main=element('div','storage-work'),summary=element('small','storage-count');
  const primary=selectInput('Transaction table',[]),source=selectInput('Saved table',[]);
  const search=textInput('Find a column','', 'search'),rows=textInput('Rows to import','','number');
  rows.min=1;rows.step=1;rows.required=true;
  const choose=selectInput('Add fields for measure',[]),measureBox=labelled('Add columns for a measure',[choose]);
  const columns=element('div','storage-fields'),example=element('div','storage-example'),detail=element('small');
  const groupName=element('strong','','Preview'),measures=element('div','storage-measures');
  const connect=checkBox('Create a local data model',!book.dataModel);
  if(book.dataModel){connect.el.disabled=true;connect.row.title='The current workbook already has a model.'}
  const relationships=element('div','storage-links'),status=element('div','storage-overview');
  const selector=group(labelled('Transaction table',[primary]),measureBox);
  const toggle=(title,value)=>action(title,()=>{
    const {fields,table}=state[index];
    for(const c of table.columns)if(matches(c)&&(!value||!c.hidden)){
      if(value)fields.add(c.name);else fields.delete(c.name);
    }
    redraw();update();
  },'outline');
  const keys=action('Include keys',()=>{
    const {data}=storageSchema(catalog,state,primary.value,true);
    for(const l of data.links){
      const left=state.find(s=>s.table.name===(l.from||data.table)),right=state.find(s=>s.table.name===l.table);
      if(!right.fields.size&&!left.fields.size)continue;
      for(const key of modelPath(data,l.table)){
        state.find(s=>s.table.name===(key.from||data.table)).fields.add(key.field);
        state.find(s=>s.table.name===key.table).fields.add(key.key);
      }
    }
    redraw();update();
  },'outline');
  const matches=c=>c.name.toLowerCase().includes(search.value.trim().toLowerCase());
  const edit=element('div','storage-config'),view=element('div','storage-preview');
  edit.append(labelled('Choose a table',[source]),group(search,toggle('All visible',true),toggle('Clear',false)),columns,
    group(labelled('First rows to import',[rows]),detail));
  view.append(group(groupName,flexSpace(),keys),example,relationships,measures);
  const layout=element('div','storage-selection');layout.append(edit,view);
  status.append(connect.row,summary);
  main.append(status,selector,reportBox,layout);
  const existing=book.dataModel?' This workbook already has a model. Its settings stay in place.':'';
  dialog.content.append(element('small','','Choose an Excel Open XML workbook with a saved Power Pivot model. VBA is omitted. Selected columns become new sheets. No database connection or refresh is required.'+existing),
    file,main);
  dialog.ok.disabled=main.hidden=true;
  function choices(){
    const result=storageSchema(catalog,state,primary.value,true).data;
    choose.replaceChildren(new Option('Choose a saved measure…',''),...result.measures.map(m=>new Option(m.name,m.name)));
    measureBox.hidden=!result.measures.length;
    keys.hidden=!catalog.links.some(l=>l.from===primary.value);
    reports=storageReports(catalog,state,primary.value);
    report.replaceChildren(new Option('Tables only',''),...reports.map((r,j)=>
      new Option(r.sheet+' · '+r.view.name+' · '+r.metrics.size+' of '+r.view.values.length+' measures',j)));
  }
  function redraw(){
    const {fields,table}=state[index];
    columns.replaceChildren();
    for(const c of table.columns.filter(matches)){
      const box=checkBox(c.name,fields.has(c.name));
      const info=[c.label,...(c.calculated?['saved value']:[]),...(c.hidden?['hidden']:[])].join(' · ');
      box.row.append(element('small','',info));box.el.setAttribute('aria-label',c.name);
      box.el.onchange=()=>{if(box.el.checked)fields.add(c.name);else fields.delete(c.name);update()};
      columns.append(box.row);
    }
    if(!columns.childElementCount)columns.append(element('small','','No matching columns.'));
  }
  function changeTable(){
    index=+source.value;search.value='';
    const {table,count}=state[index];rows.value=count;rows.max=table.count;
    detail.textContent='of '+table.count.toLocaleString('en-US')+(table.skipped?' · '+table.skipped+' unsupported columns':'');
    redraw();columns.scrollTop=0;update();
  }
  function sample(){
    example.replaceChildren();
    const {fields,table,count}=state[index],n=Math.min(5,count);
    const shown=table.columns.filter(c=>fields.has(c.name));
    groupName.textContent=table.name+' · '+shown.length+' of '+table.columns.length;
    if(!n||!Number.isInteger(n)||n<0||!fields.size){
      example.append(element('small','','Select columns to see their saved values.'));return;
    }
    const sample=element('div','summary-sample');
    sample.style.gridTemplateColumns='repeat('+Math.min(12,shown.length)+',minmax(105px,1fr))';
    const data=shown.slice(0,12).map(c=>catalog.read(c,n));
    for(const c of shown.slice(0,12))sample.append(element('span','head',c.name));
    for(let y=0;y<n;y++)for(const [x,values] of data.entries()){
      const v=values[y],format=storageColumnFormat(shown[x]);
      const text=format&&v?renderedValue(v,+v,{numFmt:format}):v.replace(/^'/,'');
      const cell=element('span',![130,11].includes(shown[x].type)?'amount':'',text);
      cell.title=text;sample.append(cell);
    }
    example.append(sample);
    if(shown.length>12)example.append(element('small','','Showing the first 12 fields.'));
  }
  function update(){
    dialog.message.textContent='';dialog.ok.disabled=true;
    relationships.replaceChildren();measures.replaceChildren();
    selector.hidden=!connect.el.checked;
    reportBox.hidden=!connect.el.checked||!reports.length;
    const selectedReport=reportChoice();
    reportNote.textContent=selectedReport?selectedReport.rows.length+' rows · '+selectedReport.cols.length+
      ' columns · Live formulas with saved labels. '+
      (selectedReport.metrics.size<selectedReport.view.values.length?'Unsupported measures omitted.':''):
      'Add a sheet of live CUBEVALUE formulas with the saved row and column labels.';
    for(const [j,s] of state.entries())source.options[j].textContent=s.table.name+' · '+s.fields.size+' selected';
    const selected=state.filter(s=>s.fields.size);
    const cells=selected.reduce((sum,s)=>sum+s.fields.size*(s.count+1),0);
    summary.textContent=selected.length+' of '+state.length+' tables · '+cells.toLocaleString('en-US')+' cells';
    try{
      sample();
      if(!selected.length)return;
      const plan=storagePlan(catalog,state,primary.value,connect.el.checked,reportChoice());
      if(plan.data){
        relationships.append(element('b','','Relationships'));
        for(const l of plan.data.links)relationships.append(element('code','',(l.from?l.from+'['+l.field+']':l.field)+' → '+l.table+'['+l.key+']'));
        if(!plan.data.links.length)relationships.append(element('small','','No matching key pairs selected.'));
        measures.append(element('b','','Measures'));
        for(const m of plan.data.measures){
          const item=element('span','',m.name);item.title=m.formula||m.op+'('+m.column+')';measures.append(item);
        }
        for(const name of plan.converted)measures.append(element('small','',name+' uses the numeric expression inside FORMAT instead of rounded text.'));
        if(plan.skipped)measures.append(element('small','',plan.skipped+' measures need other columns or use unsupported expressions.'));
      }
      dialog.ok.disabled=false;
    }catch(e){dialog.message.textContent=e.message}
  }
  file.onchange=async()=>{
    const version=++generation,selected=file.files[0];
    dialog.ok.disabled=true;main.hidden=true;
    if(!selected)return;
    dialog.message.textContent='Reading saved table definitions…';
    try{
      if(selected.size>64*1024*1024)throw Error('Choose an Excel file up to 64 MB.');
      const bytes=new Uint8Array(await selected.arrayBuffer());
      if(generation!==version||!dialog.dialog.open)return;
      catalog=savedModel(bytes);
      state=storageSelection(catalog).sort((a,b)=>b.count-a.count);
      primary.replaceChildren(...state.map(s=>new Option(s.table.name,s.table.name)));
      source.replaceChildren(...state.map((s,i)=>new Option(s.table.name,i)));
      const first=state.findIndex(s=>catalog.links.some(l=>l.from===s.table.name));
      source.value=String(Math.max(0,first));primary.value=state[+source.value].table.name;
      main.hidden=false;
      choices();changeTable();
    }catch(e){dialog.message.textContent=e.message}
  };
  search.oninput=redraw;source.onchange=changeTable;
  rows.oninput=()=>{state[index].count=+rows.value;update()};
  primary.onchange=()=>{
    source.value=String(state.findIndex(s=>s.table.name===primary.value));choices();changeTable();
  };
  connect.el.onchange=update;
  report.onchange=()=>{
    try{
      const saved=reportChoice();
      if(saved)selectStorageReport(catalog,state,saved);
      source.value=String(state.findIndex(s=>s.table.name===primary.value));changeTable();
    }catch(e){dialog.ok.disabled=true;dialog.message.textContent=e.message}
  };
  choose.onchange=()=>{
    if(!choose.value)return;
    try{
      selectStorageMeasure(catalog,state,primary.value,choose.value);choose.value='';
      source.value=String(state.findIndex(s=>s.table.name===primary.value));changeTable();
    }catch(e){dialog.message.textContent=e.message}
  };
  dialog.open(file);
}
