"use strict";
// A saved plan consists of inert options and source references. Only a user
// action starts a preview or refresh. Never evaluate script supplied in a plan.
const transformActions={
  keep:'Choose columns',drop:'Remove columns',reorder:'Reorder columns',rename:'Rename columns',
  type:'Change type',text:'Format text',replace:'Replace values',fill:'Fill',errors:'Replace errors',
  filter:'Filter rows',sort:'Sort rows',distinct:'Remove duplicates',slice:'Keep or remove rows',
  reverse:'Reverse rows',removeEmpty:'Remove blank rows',removeErrors:'Remove errors',
  split:'Split column',combine:'Merge columns',index:'Index column',constant:'Fixed value',extract:'Extract split item',cases:'Conditional column',duplicate:'Duplicate column',date:'Date calculation',rank:'Rank column',if:'Conditional column',formula:'Custom column',
  promote:'Use first row as headers',demote:'Use headers as first row',transpose:'Transpose',
  group:'Group by',pivot:'Pivot column',unpivot:'Unpivot columns',append:'Append queries',join:'Merge queries',
  cross:'Cross join',joinFlat:'Join tables',joinSummary:'Merge and summarize',parameter:'Filter by query value'
};
const transformTests=[['eq','Equals'],['ne','Does not equal'],['gt','Greater than'],['ge','Greater than or equal to'],
  ['lt','Less than'],['le','Less than or equal to'],['contains','Contains'],['excludes','Does not contain'],
  ['begins','Begins with'],['ends','Ends with'],['empty','Is null'],['present','Is not null'],['error','Is an error'],['valid','Is not an error']];
const transformAggregates=[['sum','Sum'],['average','Average'],['rows','Count rows'],['count','Count values'],['unique','Count distinct'],
  ['min','Minimum'],['max','Maximum'],['median','Median'],['stddev','Standard deviation'],['first','First'],['last','Last']];
const transformJoins=[['left','Left outer'],['inner','Inner'],['full','Full outer'],['right','Right outer'],
  ['leftAnti','Left anti'],['rightAnti','Right anti'],['leftSemi','Left semi'],['rightSemi','Right semi']];
const transformDataLimit=16*1024*1024;
function transformShape(data){
  const cols=data.columns.length,rows=data.cells.length/cols;
  if(!cols||cols>256||!Number.isInteger(rows)||rows>50000||cols*(rows+1)>blockLimit)
    throw Error('Use up to 256 columns, 50,000 rows and 250,000 cells per source.');
  return {cols,rows};
}
function validTransformSource(s){
  const bad=()=>{throw Error('Invalid query source.')};
  if(!s||typeof s!=='object')bad();
  if(['range','sheet'].includes(s.kind)){
    if(typeof s.ref!=='string'||!s.ref||s.ref.length>1024||s.header!=null&&typeof s.header!=='boolean')bad();
  }else if(s.kind==='series')validQuerySeries(s);
  else if(s.kind==='file'){
    if(typeof s.name!=='string'||s.name.length>512||!Array.isArray(s.frame?.columns)||!Array.isArray(s.frame?.cells))bad();
    transformShape(s.frame);
    if(s.pick!=null)validFilePick(s.pick);
    if(s.frame.columns.some(v=>typeof v!=='string'||v.length>1024)||s.frame.cells.some(v=>typeof v!=='string'||v.length>65535||
      v&&v[0]!=='s'&&!/^(?:b[01]|e#[A-Z0-9_/.!?]+)$/.test(v)&&
      (!/^[ndt]-?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/.test(v)||!Number.isFinite(+v.slice(1)))))bad();
  }else if(s.kind==='connection'){
    if(!s.name||typeof s.name!=='string'||s.name.length>255)bad();
  }else if(s.kind==='local'||s.kind==='sheets'){
    if(!s.sql||typeof s.sql!=='string'||s.sql.length>131072||!readSQL(s.sql))bad();
  }else bad();
}
function transformRecord(step,source=0){
  return {op:step.op,mode:step.mode??'',fields:step.fields??[],labels:step.labels??[],args:step.args??[],
    source,count:step.count??0,delta:step.delta??1,ignore_case:step.ignoreCase??false};
}
function validTransform(plan,checkSource=validTransformSource){
  const bad=()=>{throw Error('Invalid Get & Transform steps.')};
  if(!plan||!Array.isArray(plan.steps)||plan.steps.length>64)bad();
  checkSource(plan.source);
  let count=1;
  for(const step of plan.steps){
    if(!step||typeof step.op!=='string'||!Object.hasOwn(transformActions,step.op))bad();
    const item=transformRecord(step);
    if(typeof item.mode!=='string'||item.mode.length>60||typeof item.ignore_case!=='boolean'||
      !Number.isSafeInteger(item.count)||!Number.isSafeInteger(item.delta))bad();
    for(const arr of [item.fields,item.labels,item.args])if(!Array.isArray(arr)||arr.length>257||arr.some(v=>typeof v!=='string'||v.length>32768))bad();
    const merge=['cross','join','joinFlat','joinSummary','parameter'].includes(step.op);
    if(merge&&step.other?.kind==='current')continue;
    if(merge||step.op==='append'){checkSource(step.other);count++}
    else if(step.other!=null)bad();
  }
  if(count>33||JSON.stringify(plan).length>transformDataLimit)bad();
}
function validateTransforms(next){
  if(next.transforms==null)return;
  if(!Array.isArray(next.transforms)||next.transforms.length>100)throw Error('Use up to 100 saved transforms.');
  const names=new Set();
  for(const item of next.transforms){
    if(typeof item?.name!=='string'||!item.name.trim()||item.name.length>255||names.has(item.name.toUpperCase()))throw Error('Use a unique query name.');
    names.add(item.name.toUpperCase());validTransform(item.plan);
  }
}
function* transformSources(workbook=book){
  for(const [i,s] of workbook.sheets.entries())if(s.query?.source==='transform'){
    for(const source of planSources(s.query.plan))yield {source,i,title:s.name+' · transformation',owner:s};
  }
  for(const item of workbook.transforms||[]){
    for(const source of planSources(item.plan))yield {source,i:workbook.index,title:item.name+' · transformation',connection:item};
  }
}
function planSources(plan){
  return [plan.source,...plan.steps.flatMap(step=>step.other?[step.other]:[])];
}
function transformLabel(source){
  if(source.kind==='current')return 'Current result';
  if(source.kind==='series')return source.name+' · '+source.count.toLocaleString()+' '+source.series;
  if(source.kind==='range')return source.ref;
  if(source.kind==='sheet')return source.ref.replace(/!\$?A\$?1$/i,'');
  if(source.kind==='file'||source.kind==='connection')return source.name;
  return sourceNames[source.kind]+' · '+source.sql.slice(0,50);
}
function transformColumns(fields){
  const seen=new Set();
  return fields.map((v,i)=>{
    const name=String(v??'').trim()||'Column'+(i+1);
    let label=name;
    for(let k=2;seen.has(label.toUpperCase());k++)label=name+'.'+k;
    seen.add(label.toUpperCase());
    return label;
  });
}
function transformLiteral(v){
  if(v==null)return '';
  if(typeof v==='number')return 'n'+v;
  if(typeof v==='boolean')return v?'b1':'b0';
  return 's'+(typeof v==='object'?JSON.stringify(v):String(v));
}
function transformRaw(raw){
  if(!raw)return '';
  if(raw==='b1'||raw==='b0')return raw==='b1'?'TRUE':'FALSE';
  if(raw.startsWith('s'))return "'"+raw.slice(1);
  if(raw[0]==='e'&&!/^e#[A-Z0-9_/.!?]+$/i.test(raw))throw Error('Invalid error value in the query result.');
  if((raw[0]==='d'||raw[0]==='n'||raw[0]==='t')&&!numeric(raw.slice(1)))throw Error('Invalid numeric value in the query result.');
  return raw.slice(1);
}
// Render times only for previews. The worksheet receives the underlying
// number, including partial seconds and days in an elapsed time.
function transformTimeMask(raw){
  const n=+raw.slice(1),d=raw[0]==='d';
  if(d&&Number.isInteger(n))return 'yyyy-mm-dd';
  const seconds=(n%1)*86400;
  const fraction=Math.abs(seconds-Math.round(seconds))>1e-6?'.000':'';
  return (d?'yyyy-mm-dd hh:mm:ss':n>=1?'[h]:mm:ss':'hh:mm:ss')+fraction;
}
function transformText(raw){
  if(!raw)return '';
  if(raw.startsWith('s'))return raw.slice(1);
  if(/^[dt]/.test(raw))return Codec.SSF.format(transformTimeMask(raw),+raw.slice(1));
  return transformRaw(raw);
}
function transformFromSQL(result){
  if(result.truncated)throw Error('The query result was truncated. Use a narrower query.');
  const frame={columns:transformColumns(result.columns),cells:result.rows.flatMap(row=>row.map(v=>transformLiteral(typeof v==='object'&&v?sqlDisplay(v):v)))};
  transformShape(frame);
  return frame;
}
function transformFromFile(text,name,separator){
  if(text.length>transformDataLimit)throw Error('Use a file up to 16 MiB.');
  text=text.replace(/^\uFEFF/,'');
  let columns=[],cells=[];
  if(/\.json$/i.test(name)||separator==='json'){
    const rows=JSON.parse(text);
    if(!Array.isArray(rows)||!rows.length||!rows.every(row=>row&&typeof row==='object'&&!Array.isArray(row)))throw Error('Use a JSON array of records.');
    columns=Array.from(new Set(rows.flatMap(Object.keys)));
    if(columns.length>256||columns.length*(rows.length+1)>blockLimit)throw Error('The JSON records exceed the column or cell limit.');
    cells=rows.flatMap(row=>columns.map(key=>transformLiteral(Object.hasOwn(row,key)?row[key]:null)));
  }else{
    const sep=separator||(/\.tsv$/i.test(name)?'\t':',');
    const rows=csvRows(text,sep,blockLimit),width=rows.reduce((n,r)=>Math.max(n,r.length),0);
    if(width>256||rows.length*width>blockLimit)throw Error('Reduce the number of columns or rows.');
    columns=seq(width).map(j=>rows[0][j]);
    cells=rows.slice(1).flatMap(r=>seq(width).map(j=>r[j]?'s'+r[j]:''));
  }
  const frame={columns:transformColumns(columns),cells};
  transformShape(frame);
  return {kind:'file',name,frame};
}
function transformArea(source){
  if(source.ref==='#REF!')throw Error('The input range was deleted. Choose another source.');
  const table=source.kind==='range'&&tableByName(source.ref.replace(/\[#All\]$/i,''));
  if(table){
    const {i,table:t}=table;
    return {i,range:tableBody(t),headings:t.columns.map(c=>c.name),table:t};
  }
  const area=sourceArea(source.ref,-1);
  if(area.i<0)throw Error('Give the source worksheet as well as the range.');
  if(source.kind==='sheet'){
    const s=book.sheets[area.i];
    if(s.query)area.range=[0,0,s.query.width-1,s.query.height-1];
    else{const {x,y}=usedBounds(s);area.range=[0,0,x,y]}
  }
  return area;
}
function transformFromRange(source,area=transformArea(source)){
  return transformBlock(book,model,area,source.header!==false);
}
// A foreign workbook contributes values only. Its model, number formats and
// date system belong to it even when the destination happens to be active.
function transformBlock(workbook,engine,{i,range:[l,t,r,d],headings},firstRow){
  const header=!headings&&firstRow;
  const width=r-l+1;
  if(width>256||d-t+1>50001)throw Error('Choose up to 256 columns and 50,000 data rows.');
  safeArea(l,t,r,Math.max(t,d));
  const columns=headings||seq(width).map(j=>header?engine.getCell(i,t+1,l+j+1)?.text:'Column'+(j+1));
  const cells=[];
  for(let y=t+Number(header);y<=d;y++)for(let x=l;x<=r;x++){
    cells.push(transformCell(workbook,engine,i,x,y));
  }
  const frame={columns:transformColumns(columns),cells};
  transformShape(frame);
  return frame;
}
function transformCell(workbook,engine,i,x,y){
  const s=workbook.sheets[i];
  const v=engine.getCell(i,y+1,x+1);
  if(!v?.type)return '';
  if(v.type===4)return v.text==='TRUE'?'b1':'b0';
  if(v.type===1){
    const style=s.styles[ref(x,y)]||s.rowStyles?.[y]||s.columnStyles?.[x]||workbook.cellStyles?.[0]?.format;
    const date=['date','datetime'].includes(style?.format)||/^(?:\d{4}-\d\d-\d\d|\d{1,2}\/\d{1,2}\/\d{4})(?:\s|$)/.test(v.formatted)||
      (!!(style?.numFmt||v.rich?.format)&&Codec.SSF.is_date(style?.numFmt||v.rich?.format));
    const time=['time','duration'].includes(style?.format)||/^\d{1,2}:\d\d(?::\d\d)?(?:\s*[AP]M)?$/i.test(v.formatted)||
      date&&/(?:h|s)/i.test(style?.numFmt||v.rich?.format||'')&&!/[yd]/i.test(style?.numFmt||v.rich?.format||'');
    // Query frames store dates independently of the worksheet epoch.
    return time?'t'+v.text:date?'d'+String(+v.text+excelOffset(!!workbook.date1904)):'n'+v.text;
  }
  return (v.type===16?'e':'s')+v.text;
}
function transformRows(frame){
  const {rows,cols}=transformShape(frame);
  return seq(rows).map(i=>frame.cells.slice(i*cols,(i+1)*cols));
}
function transformResult(frame){
  const typed=transformRows(frame);
  return {columns:frame.columns,rows:typed.map(row=>row.map(cell=>{
    if(!cell)return null;
    if(/^[dnt]/.test(cell))return +cell.slice(1);
    if(cell[0]==='b')return cell==='b1';
    return cell.slice(1);
  })),typed,frame};
}
