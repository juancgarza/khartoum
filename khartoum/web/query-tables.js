"use strict";
function queryTableLinks(workbook=book){
  return workbook.sheets.flatMap(s=>(s.tables||[]).filter(t=>t.queryName).map(t=>({s,t})));
}
function queryConnection(table){
  const c=book.transforms?.find(item=>item.name.toUpperCase()===table?.queryName?.toUpperCase());
  if(!c)throw Error('Missing connection for table '+table.name+'.');
  return c;
}
// Output tables and editable local inputs share the same typed layout.
// Only output tables carry a refresh connection.
function queryTableSheet(tab,name,result,queryName){
  const s=sheet(tab,queryRows(result));
  queryStyle(s,result);s.freezeRows=1;
  const t={name,header:true,totals:false,style:'TableStyleMedium3',stripes:true,
    range:[0,0,result.columns.length-1,result.rows.length],columns:result.columns.map(name=>({name}))};
  if(queryName)t.queryName=queryName;
  s.tables=[t];
  for(let x=0;x<result.columns.length;x++)delete s.styles[ref(x,0)];
  validateTable(s,t,book);
  return s;
}
function addQueryTable(result,plan,title){
  if(book.sheets.length>=maxSheets)throw Error('This workbook already has '+maxSheets+' sheets.');
  if(book.transforms?.length>=100)throw Error('Use up to 100 connections.');
  if(title.length>255||book.transforms?.some(c=>c.name.toUpperCase()===title.toUpperCase()))throw Error('Use a unique query name up to 255 characters.');
  const tab=uniqueName(title.replace(/[\\/:?*\[\]']/g,' ').trim().slice(0,31)||'Query');
  let name=title;
  try{validateTableName(name)}catch{name=newTableName('Result')}
  const s=queryTableSheet(tab,name,result,title);
  rememberTab();
  change(()=>{
    book.sheets.push(s);book.index=book.sheets.length-1;
    (book.transforms??=[]).push({name:title,plan:structuredClone(plan)});
  });
  switchTo(book.index);notice('Loaded '+s.name+' · '+name);
}
function updateQueryTable(t,data){
  const target=tableByName(t.name);
  if(!target||target.table!==t)throw Error('Reopen the linked table.');
  const s=book.sheets[target.i],rows=queryRows(data).slice(1);
  const [l,top,r,d]=tableBody(t);
  if(t.totals||!t.header||t.columns.some(c=>c.formula))throw Error('Remove totals and calculated columns from '+t.name+' before refreshing.');
  if(t.columns.length!==data.columns.length||t.columns.some((c,i)=>c.name!==data.columns[i]))
    throw Error('Column names or order changed for '+t.name+'. Load the changed query into a new table.');
  const end=top+rows.length-1,range=[l,top-1,r,end];
  checkTableRange(s,range,t);
  if(sheetPivots(s).some(p=>overlap(p.range,range))||getExtent(s).spills.some(m=>overlap(m,range)))throw Error('Move the report or spilled array away from '+t.name+'.');
  for(let y=d+1;y<=end;y++)for(let x=l;x<=r;x++){
    const addr=ref(x,y);
    if(s.rows[y]?.[x]||s.notes?.[addr]||s.threads?.[addr]||s.links?.[addr]||s.pictures?.[addr])
      throw Error(s.name+' needs space at '+addr+'. Move that cell before refreshing.');
  }
  for(let y=top;y<=Math.max(d,end);y++)for(let x=l;x<=r;x++){
    if(/^[=@]/.test(s.rows[y]?.[x]||''))throw Error('Remove the formula at '+s.name+'!'+ref(x,y)+' before refreshing.');
    put(s,x,y,rows[y-top]?.[x-l]||'');
  }
  queryDateStyles(s,data,l,top);
  t.range=range;clearBounds(s);
}
function queryTargetList(sheets){
  const targets=[];
  for(const s of sheets){
    if(s.query)targets.push(s);
    for(const t of s.tables||[])if(t.queryName)targets.push(t);
  }
  return targets;
}
function readQueryTables(target,files,rels,warnings){
  const pending=pendingQueryFiles.get(target);
  if(!target.transforms?.length&&!pending)return;
  const waiting=new Set(pending?.waiting.map(c=>c.name));
  const path=[...rels.values()].find(r=>r.type==='connections'&&!r.external)?.target;
  if(!path||!files[path])return;
  const ids=new Map();
  try{
    for(const connection of descendants(xmlPart(files,path),'connection')){
      const properties=attr(child(connection,'dbPr'),'connection');
      if(!/(?:^|;)\s*Provider\s*=\s*Microsoft\.Mashup\.OleDb\.1\s*(;|$)/i.test(properties))continue;
      const match=/(?:^|;)\s*Location\s*=\s*("(?:[^"]|"")*"|[^;]+)(?:;|$)/i.exec(properties);
      const name=match?.[1].trim().replace(/^"|"$/g,'').replaceAll('""','"');
      if(name&&(waiting.has(name)||target.transforms?.some(c=>c.name===name)))ids.set(attr(connection,'id'),name);
    }
    for(const s of target.sheets)for(const t of s.tables||[]){
      const tablePath=queryTableParts.get(t);
      if(!tablePath)continue;
      const link=[...relationships(files,tablePath).values()].find(r=>r.type==='queryTable'&&!r.external);
      if(!link?.target||!files[link.target])continue;
      const query=xmlPart(files,link.target).documentElement;
      const name=ids.get(attr(query,'connectionId'));
      if(name&&query.localName==='queryTable'){
        const rangeName=attr(query,'name');
        const alias=/^ExternalData_\d+$/i.test(rangeName)?rangeName:'';
        if(waiting.has(name)){
          const [l,top,r,d]=t.range;
          const check=querySignature(s,r-l+1,d-top+1,l,top);
          pending.links.push({name,table:t.name,sheet:s.name,range:t.range.slice(),alias,check});
          continue;
        }
        t.queryName=name;
        if(alias)t.queryRangeName=alias;
      }
    }
  }catch{warnings.add('Some Power Query result tables could not be linked. The saved cells were kept.')}
}
const queryTableParts=new WeakMap();
function queryTableActions(table){
  return [
    ['Refresh table query',()=>refreshLinks(false,[table]),'RefreshCw'],
    ['Edit table query…',()=>transformEditor({connection:queryConnection(table)}),'TableColumnsSplit'],
    ['Unlink table query',()=>change(()=>delete table.queryName,true),'Unlink']
  ];
}
