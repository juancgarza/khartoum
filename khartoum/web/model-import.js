"use strict";
function storageSelection(catalog){
  return catalog.tables.map(table=>({table,fields:new Set(),count:table.count}));
}
function storageSchema(catalog,state,primary,all=false){
  const tables=new Map();
  for(const {table,fields} of state){
    const columns=table.columns.filter(c=>all||fields.has(c.name));
    if(columns.length)tables.set(table.name.toUpperCase(),{name:table.name,columns});
  }
  const has=(table,field)=>tables.get(table.toUpperCase())?.columns.some(c=>c.name===field);
  const links=modelBranches(primary,catalog.links.filter(l=>has(l.from,l.field)&&has(l.table,l.key)));
  const stored=state.find(s=>s.table.name===primary)?.table.columns;
  const {result:measures,skipped,converted}=localMeasures(catalog.commands,tables,links,primary,stored);
  return {tables,data:{table:primary,links,measures},skipped,converted};
}
function selectStorageMeasure(catalog,state,primary,name){
  const {tables,data}=storageSchema(catalog,state,primary,true);
  const plans=compileMeasures(data,[...tables.values()]);
  const seen=new Set();
  const choose=(source,column)=>{
    const tab=state.find(s=>s.table.name===source);
    if(!tab||!tab.table.columns.some(c=>c.name===column))throw Error('Unavailable column '+column+'.');
    tab.fields.add(column);
  };
  function visit(name){
    if(seen.has(name))return;
    const m=data.measures.find(m=>m.name===name);
    if(!m)throw Error('Choose an available measure.');
    seen.add(name);
    if(m.column)choose(primary,m.column);
    for(const r of plans.get(m)?.refs||[]){
      if(r.measure)visit(r.measure);
      if(r.column)choose(r.table,r.column);
      if(r.table&&r.table!==primary){
        for(const link of modelPath(data,r.table)){
          choose(link.from||primary,link.field);choose(link.table,link.key);
        }
      }
    }
  }
  visit(name);
  const from=state.find(s=>s.table.name===primary);
  if(!from.fields.size)from.fields.add(from.table.columns[0].name);
}
function storagePlan(catalog,state,primary,connect,report){
  if(!connect)report=null;
  const selected=state.filter(s=>s.fields.size);
  if(!selected.length)throw Error('Choose at least one column.');
  if(selected.length+book.sheets.length+Number(!!report)>maxSheets)throw Error('Make room for the new sheets.');
  if(connect&&book.dataModel)throw Error('This workbook already has a model. Import the tables as sheets only.');
  if(connect&&!selected.some(s=>s.table.name===primary))throw Error('Choose a column in the transaction table '+primary+'.');
  if(connect)selected.sort((a,b)=>Number(b.table.name===primary)-Number(a.table.name===primary));
  const used=new Set(),tabs=[],names=new Map();
  let cells=0;
  for(const {table,fields,count} of selected){
    if(!Number.isInteger(count)||count<1||count>table.count)throw Error('Choose 1 to '+table.count.toLocaleString('en-US')+' rows for '+table.name+'.');
    const columns=table.columns.filter(c=>fields.has(c.name));
    if(columns.length!==fields.size)throw Error('Select valid fields in '+table.name+'.');
    cells+=(count+1)*columns.length;
    if(cells>blockLimit)throw Error('Choose fewer columns or rows. This import can contain '+blockLimit.toLocaleString('en-US')+' cells including headings.');
    let label=table.name;
    try{validateTableName(label);if(used.has(label.toUpperCase()))throw Error()}
    catch{label=newTableName('ModelTable',used)}
    used.add(label.toUpperCase());names.set(table.name,label);
    const base=uniqueName(table.name);
    let title=base;
    for(let i=2;tabs.some(t=>t.title.toUpperCase()===title.toUpperCase());i++)title=uniqueName(base.slice(0,22)+' '+i);
    tabs.push({columns,count,label,title,table});
  }
  if(!connect)return {tabs,cells};
  const {tables,data,skipped,converted}=storageSchema(catalog,state,primary);
  if(report)validateStorageReport(report,state,data);
  changeMeasureReferences(data,[...tables.values()],(r,edit)=>{
    if(r.node.table&&names.has(r.table)&&names.get(r.table)!==r.table)
      edit(r.node.table,measureTableToken(names.get(r.table)));
  });
  for(const l of data.links){l.table=names.get(l.table);if(l.from)l.from=names.get(l.from)}
  data.table=names.get(data.table);
  if(!data.measures.length)data.measures.push({name:'Rows',column:'',op:'COUNTROWS'});
  return {tabs,cells,data,skipped,converted,report,names};
}
function storageColumnFormat(c){
  return c.type===6?'#,##0.0000':c.type===7?'yyyy-mm-dd':null;
}
// Prepare every sheet and relationship before the single undoable change.
// No image data, provider bindings or executable expressions are imported.
function importStorage(catalog,plan){
  const result=[];
  let characters=0;
  for(const {columns,count,title,label} of plan.tabs){
    const tab=sheet(title,[columns.map(c=>excelLiteral(c.name))]);
    tab.widths={};tab.columnStyles={};tab.freezeRows=1;tab.heights={0:32};
    for(let i=0;i<count;i++)tab.rows.push([]);
    for(const [x,c] of columns.entries()){
      const values=catalog.read(c,count);
      const format=storageColumnFormat(c);
      if(format)tab.columnStyles[x]={numFmt:format};
      let w=c.name.length+3;
      for(const [j,v] of values.entries()){
        if((characters+=v.length)>24000000)throw Error('This selection has too much text. Choose fewer columns.');
        if(j<100)w=Math.max(w,v.length);
        tab.rows[j+1].push(v);
      }
      tab.widths[x]=Math.max(125,Math.min(320,w*8+24));
    }
    tab.tables=[{name:label,header:true,totals:false,stripes:true,style:'TableStyleMedium3',
      range:[0,0,columns.length-1,count],columns:columns.map(c=>({name:c.name}))}];
    result.push(tab);
  }
  const combined={...book,sheets:book.sheets.concat(result)};
  for(const s of result)validateTable(s,s.tables[0],combined);
  if(plan.data){
    combined.dataModel=plan.data;
    const plans=checkModel(combined);
    for(const l of plan.data.links){
      const tab=result.find(s=>s.tables[0].name===l.table);
      const j=tab.tables[0].columns.findIndex(c=>c.name===l.key),seen=new Set();
      for(let i=1;i<tab.rows.length;i++){
        const key=tab.rows[i][j].toUpperCase();
        if(seen.has(key))throw Error(l.table+'['+l.key+'] has duplicate keys. Import as sheets without a model.');
        seen.add(key);
      }
    }
    if(plan.report)result.unshift(restoredModelSheet(plan,combined,plans));
  }
  rememberTab();
  change(()=>{
    book.index=book.sheets.length;book.sheets.push(...result);
    if(plan.data)book.dataModel=plan.data;
  });
  switchTo(book.index);select(0,0);
  notice('Imported '+plan.cells.toLocaleString('en-US')+' cells on '+result.length+' sheet'+(result.length===1?'':'s')+'.'+
    (plan.report?' Report rebuilt with live CUBEVALUE formulas.':plan.data?' Build a report in Data → Data model.':''));
}
