"use strict";
// A file link is an ordinary local worksheet. Its refresh instructions name
// the selected source tab and coordinates, never a URL, path or file handle.
// Reopening a workbook is entirely offline. Only a user-picked file can refresh it.
const workbookSourceNS='urn:khartoum:workbook-source:1';
function linkAreas(areas){
  if(!Array.isArray(areas)||!areas.length||areas.length>4096)throw Error('Choose 1–4,096 source ranges.');
  const points=new Set(),ranges=[];
  for(const area of areas){
    if(!Array.isArray(area)||area.length!==4)throw Error('Invalid workbook link range.');
    safeArea(...area,Number.MAX_SAFE_INTEGER);
    const [l,t,r,d]=area;
    if(l===r&&t===d)points.add(t*maxCols+l);
    else ranges.push(area);
  }
  let remaining=16000000;
  return (x,y)=>{
    if(points.has(y*maxCols+x))return true;
    remaining-=ranges.length;
    if(remaining<0)throw Error('Use fewer separate ranges for this workbook link.');
    return ranges.some(r=>inRect(x,y,r));
  };
}
function linkCoordinates(link){
  return [...link.regions.values(),...Array.from(link.points,addr=>rangeOf(addr))];
}
function originalLinkAreas(source){
  if(!source.offset)return source.areas;
  return source.areas.map(r=>r.map((v,i)=>v-source.offset[i%2]));
}
function shiftWorkbookSource(s,shiftedRange,span){
  const source=s.workbookSource;
  if(!source)return;
  let delta;
  const areas=source.areas.map(r=>{
    const dest=shiftedRange(r);
    if(dest)delta??=[dest[0]-r[0],dest[1]-r[1]];
    if(!dest||span?.touches(r)&&!span.contains(r)||dest.some((v,i)=>v-r[i]!==delta[i%2]))
      throw Error('This would split the linked cells. Move them together or break the link in Data → Workbook links.');
    return dest;
  });
  if(!delta?.some(Boolean))return;
  source.areas=areas;
  if(!source.table)source.offset=delta.map((v,k)=>v+(source.offset?.[k]||0));
  checkWorkbookSource(s);
}
function checkWorkbookSource(s,source=s.workbookSource){
  if(source==null)return;
  if(s.chartSheet||typeof source.sheet!=='string'||/[\x00-\x1f]/.test(source.sheet)||
      source.stamp!=null&&(typeof source.stamp!=='string'||!/^[a-f0-9]{64}$/.test(source.stamp)))throw Error('Invalid worksheet link.');
  validateName(source.sheet);
  linkAreas(source.areas);
  if(source.offset!=null){
    if(!Array.isArray(source.offset)||source.offset.length!==2||!source.offset.every(Number.isSafeInteger)||source.table!=null)
      throw Error('Invalid position for the linked data.');
    linkAreas(originalLinkAreas(source));
  }
  if(source.table!=null){
    if(source.areas.length!==1)throw Error('Choose one table to link.');
    validateTableName(source.table,{sheets:[]});
    safeArea(...source.areas[0]);
  }
}
function readWorkbookSource(s,xml,warnings){
  const node=xml.getElementsByTagNameNS(workbookSourceNS,'source')[0];
  if(!node)return;
  try{
    if(node.textContent.length>196608)throw Error();
    const {sheet,areas,table,stamp,offset}=JSON.parse(node.textContent);
    const link={sheet,areas,table,stamp,offset};
    checkWorkbookSource(s,link);s.workbookSource=link;
  }catch{warnings.add('unreadable workbook refresh settings')}
}
function writeWorkbookSource({xml,s}){
  if(!s.workbookSource)return;
  checkWorkbookSource(s);
  const ext=excelExtension(xml,workbookSourceNS);
  const node=xml.createElementNS(workbookSourceNS,'kh:source');
  const {sheet,areas,table,stamp,offset}=s.workbookSource;
  node.textContent=JSON.stringify({sheet,areas,table,stamp,offset});
  ext.append(node);
}
async function openLinkFile(file,signal){
  if(!file||file.size>64*1024*1024)throw Error('Choose a workbook up to 64 MiB.');
  const native=/\.(khartoum|html)$/i.test(file.name);
  if(!native&&!officeFile(file.name))throw Error('Choose an Excel, OpenDocument or Khartoum workbook.');
  const input=!native?await openOfficeFile(file.name,new Uint8Array(await file.arrayBuffer()),signal):
    /\.html$/i.test(file.name)?openPortableFile(await file.text()):JSON.parse(await file.text());
  if(signal?.aborted)throw Error('File import canceled.');
  const source=validateWorkbook(decodeBook(input));
  // Recalculate the source locally once. Keep the open worksheet and its
  // history, pending results and filter state intact on success and failure.
  const target=book,active=model,cache=values;
  try{
    const pending=!!source.pendingResults;
    delete source.pendingResults;
    book=source;values=[];
    const computed=freshModel();
    const items=[];
    for(const [i,s] of source.sheets.entries()){
      if(s.chartSheet||s.hidden==='veryHidden')continue;
      items.push({i,s});
      for(const table of s.tables||[])items.push({i,s,table});
    }
    if(!items.length)throw Error('The selected file has no available worksheets.');
    return {source,computed,items,pending};
  }finally{book=target;model=active;values=cache}
}
function linkedTable(s){
  const data=s.workbookSource;
  if(!data?.table)return;
  const found=s.tables?.find(t=>t.range.every((v,i)=>v===data.areas[0][i]));
  if(!found||found.queryName||found.columns.some(c=>c.formula||c.totalFormula))
    throw Error('The linked table layout changed. Keep it as a local copy and make a new link.');
  return found;
}
function linkTableCheck(table,prior,link){
  const fields=table.columns.map(c=>c.name.toUpperCase());
  if(link&&[...link.columns].some(c=>!fields.includes(c.toUpperCase())))
    throw Error('Choose a table that includes the external column names.');
  if(prior&&(fields.length!==prior.columns.length||fields.some((v,i)=>v!==prior.columns[i].name.toUpperCase())||
      !!table.totals!==!!prior.totals||(table.header!==false)!==(prior.header!==false)))
    throw Error('Choose a table with the same headings in the same order and the same header and total rows.');
}
// Only the result type and value cross the file boundary. A text answer
// beginning with "=" or "+" must stay text even after saving and reopening.
function fileLinkCell(cell,style,offset){
  const {type,text}=cell;
  if(type===2)return {input:excelLiteral(text)||"'"};
  if(type===4)return {input:text==='TRUE'?'TRUE':'FALSE'};
  if(type===16&&/^#[A-Z0-9_/.?!]+$/i.test(text))return {input:text,error:true};
  if(type!==1||!Number.isFinite(+text))throw Error('The selected area includes a value that cannot be copied.');
  const mask=decimalFormat(style);
  const date=mask&&Codec.SSF.is_date(mask)&&/[dy]/i.test(mask.replace(/"[^"]*"|\\.|\\?\[[^\]]*\]/g,''));
  const time=mask&&Codec.SSF.is_date(mask);
  return {input:String(+text+(date?offset:0)),date:!!(date&&offset),
    // Strip literal text and other source-specific style metadata.
    format:date?(+text%1?'datetime':'date'):time?(/\[[hms]+\]/i.test(mask)?'duration':'time'):
      mask&&/%/.test(mask)?'percent':undefined};
}
function fileLinkCells(source,item,areas,to){
  const pick=linkAreas(areas),cells=new Map(),{computed}=source,{i,s}=item;
  const offset=excelOffset(source.source.date1904)-excelOffset(book.date1904);
  const dx=to?to[0]-areas[0][0]:0,dy=to?to[1]-areas[0][1]:0;
  const hx=new Set(hiddenAxis(s,'x')),hy=new Set([...hiddenAxis(s,'y')||[],...computed.filteredRows[i]||[]]);
  let errors=0,dates=0,hidden=0,letters=0;
  for(const [key,c] of computed.results[i].cells){
    const x=key%maxCols,y=Math.floor(key/maxCols);
    if(!pick(x,y)||!c?.type)continue;
    const data=fileLinkCell(c,sheetCellStyle(s,x,y),offset);
    if(data.error)errors++;
    if(data.date)dates++;
    if(s.hidden||hx.has(x)||hy.has(y))hidden++;
    letters+=data.input.length;
    if(cells.size>=blockLimit||letters>16000000)throw Error('Choose up to 250,000 values and 16 million characters.');
    cells.set((y+dy)*maxCols+x+dx,data);
  }
  return {cells,errors,dates,hidden};
}
function linkedInputs(s,areas){
  const includes=linkAreas(areas),map=new Map();
  for(const [x,y,v] of entries(s))if(includes(x,y))map.set(y*maxCols+x,v);
  return map;
}
function linkValuesKey(map,[x,y]){
  return JSON.stringify([...map].sort(([a],[b])=>a-b).map(([k,v])=>[k-x-y*maxCols,v.startsWith("'")?excelLiteral(v.slice(1))||"'":v]));
}
async function linkValuesStamp(key){
  if(!globalThis.crypto?.subtle)return;
  return Array.from(await sha256Bytes(new TextEncoder().encode(key)),b=>b.toString(16).padStart(2,'0')).join('');
}
function fileLinkDraft(source,item,areas,link,target){
  const {s,table}=item;
  const prior=target&&linkedTable(target);
  if(!target&&book.sheets.length>=maxSheets)throw Error('Make room for a source sheet first.');
  if(target)requireUnprotected(target);
  if(link&&link.type!==(table?'table':'sheet')||target&&!!prior!==!!table)throw Error('Choose a matching source type.');
  let local,output=target?.workbookSource.areas||areas;
  if(table){
    linkTableCheck(table,prior,link);
    areas=[table.range];
    const [l,t,r,d]=table.range,[x,y]=prior?.range||table.range;
    const range=[x,y,x+r-l,y+d-t];safeArea(...range);
    output=[range];
    if(prior)local={...prior,range};
    else local={name:newTableName('LinkedTable'),range,header:table.header!==false,totals:!!table.totals,
      style:'TableStyleMedium3',stripes:true,columns:table.columns.map(c=>({name:c.name}))};
  }
  const settings={sheet:s.name,areas:output,...table?{table:table.name}:{}};
  if(target?.workbookSource.offset)settings.offset=target.workbookSource.offset.slice();
  checkWorkbookSource(target||{},settings);
  const next=fileLinkCells(source,item,areas,output[0]);
  if(!target&&!next.cells.size)throw Error('No values were found at these addresses. Choose another source.');
  const before=target?linkedInputs(target,target.workbookSource.areas):new Map();
  const after=new Map(Array.from(next.cells,([id,v])=>[id,v.input]));
  const diff={added:0,changed:0,removed:0},samples=[];
  function compare(key,from,to){
    if(from===to)return;
    diff[from==null?'added':to==null?'removed':'changed']++;
    if(samples.length<6)samples.push([ref(key%maxCols,Math.floor(key/maxCols)),from,to]);
  }
  for(const [id,v] of before)compare(id,v,after.get(id));
  for(const [id,v] of after)if(!before.has(id))compare(id,undefined,v);
  return {owner:book,source,item,link,target,prior,local,settings,before,after,diff,samples,...next};
}

// Refresh is a single, undoable change. New table rows cannot overwrite
// existing data and a stale preview cannot commit into a changed workbook.
function linkTargetGuard(d){
  const {target,settings,prior,local}=d;
  if(!target)return;
  requireUnprotected(target);
  if(!book.sheets.includes(target)||JSON.stringify(target.workbookSource)!==d.original||
      linkValuesKey(linkedInputs(target,target.workbookSource.areas),target.workbookSource.areas[0])!==d.beforeKey||
      prior&&(prior!==linkedTable(target)||JSON.stringify(prior)!==d.priorShape))
    throw Error('The linked sheet changed. Preview it again.');
  const reserved=[...(target.merges||[]),...(target.tables||[]).filter(t=>t!==prior).map(t=>t.range),
    ...sheetPivots(target).map(t=>t.range),...(target.whatIf||[]).map(t=>t.range)];
  if(target.query||reserved.some(r=>settings.areas.some(a=>overlap(a,r))))
    throw Error('Move the overlapping merge, table or report before refreshing.');
  if(local&&local.range[3]>prior.range[3]){
    const [l,,r,b]=local.range,extra=[l,prior.range[3]+1,r,b];
    if(linkedInputs(target,[extra]).size)throw Error('Move the cells below the linked table to make room for new rows.');
  }
  const i=book.sheets.indexOf(target),contains=linkAreas(settings.areas);
  for(const [key,c] of model.results[i].cells){
    if(!contains(key%maxCols,Math.floor(key/maxCols)))continue;
    if(c?.array&&c.array!=='SingleCell')throw Error('Move array formulas away from the linked cells first.');
  }
}
async function prepareFileLink(d){
  if(d.target){
    d.original=JSON.stringify(d.target.workbookSource);
    d.priorShape=JSON.stringify(d.prior);
    d.beforeKey=linkValuesKey(d.before,d.target.workbookSource.areas[0]);
    linkTargetGuard(d);
    const stamp=await linkValuesStamp(d.beforeKey);
    d.edited=!stamp||stamp!==d.target.workbookSource.stamp;
  }
  d.settings.stamp=await linkValuesStamp(linkValuesKey(d.after,d.settings.areas[0]));
  return d;
}
function commitFileLink(d,name,confirm=false){
  const {owner,target,settings,link,prior,local,cells}=d;
  if(owner!==book)throw Error('The workbook changed. Preview the link again.');
  if((d.edited||d.hidden||d.errors||!cells.size)&&!confirm)throw Error('Review and confirm the changes first.');
  linkTargetGuard(d);
  if(!target){
    if(book.sheets.length>=maxSheets)throw Error('Make room for the source sheet first.');
    nameCheck(name);
  }
  const tab=target||sheet(name,[]);
  const destination=local?.name||tab.name;
  if(link){
    const group=workbookLinkGroups().find(g=>g.id===link.id&&g.name===link.name&&g.type===link.type);
    if(!group||group.entries.length!==link.entries.length)throw Error('The external references changed. Open Workbook links again.');
  }
  change(()=>{
    if(!target)book.sheets.push(tab);
    if(link)rewriteBook(v=>replaceWorkbookLink(link,destination,v));
    for(const key of d.before.keys())if(!cells.has(key))put(tab,key%maxCols,Math.floor(key/maxCols),'');
    for(const [key,{input,format}] of cells){
      const x=key%maxCols,y=Math.floor(key/maxCols);
      put(tab,x,y,input);
      if(format&&!decimalFormat(sheetCellStyle(tab,x,y)))editCellStyle(tab,x,y).format=format;
    }
    if(local){
      if(prior)prior.range=local.range;
      else tab.tables=[local];
      validateTable(tab,prior||local,book);
    }
    tab.workbookSource=settings;checkWorkbookSource(tab);
    if(!target){tab.tabColor='#b51c3c';tab.hideZeros=false}
  });
  if(!link&&!target){
    switchTo(book.sheets.indexOf(tab));
    const [x,y]=settings.areas[0];select(x,y);revealCell(x,y);
  }
  notice((link?'Reconnected '+link.name+' to ':target?'Refreshed ':'Created ')+destination+' · '+cells.size.toLocaleString()+' values');
}
