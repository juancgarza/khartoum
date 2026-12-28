"use strict";
// The only source for a snapshot is the externalLink part inside the XLSX
// the user opened. No file paths, connection strings or network requests.
// Unused source values never enter history JSON, exports or autosaves.
const workbookSnapshots=new WeakMap();
const snapshotChoice=':saved-values';
function keepWorkbookSnapshots(next,files,wb,rels,warnings){
  const parts=new Map();
  let budget=24*1024*1024;
  const refs=childrenNamed(firstTag(wb,'externalReferences'),'externalReference');
  if(!refs.length)return;
  for(const [i,node] of refs.entries()){
    const rel=rels.get(relAttr(node));
    if(!rel||rel.external||rel.type!=='externalLink'||!/^xl\/externalLinks\/[^/]+\.xml$/i.test(rel.target))continue;
    const data=files[rel.target];
    if(!data||data.length>Math.min(budget,8*1024*1024))continue;
    parts.set('['+(i+1)+']',data);budget-=data.length;
  }
  warnings.add('live source connections (see Data → Workbook links)');
  if(parts.size)workbookSnapshots.set(next,parts);
}
function cloneWithSnapshots(original){
  // Encoded pictures are immutable. Share their bytes across undo snapshots.
  const result=structuredClone(original.media?{...original,media:undefined}:original);
  if(original.media)result.media=original.media.slice();
  if(serviceFailures.has(original))serviceFailures.set(result,new Map(serviceFailures.get(original)));
  if(pictureFailures.has(original))pictureFailures.set(result,new Set(pictureFailures.get(original)));
  if(pendingQueryFiles.has(original))pendingQueryFiles.set(result,pendingQueryFiles.get(original));
  if(importChecks.has(original))importChecks.set(result,importChecks.get(original));
  if(workbookSnapshots.has(original))workbookSnapshots.set(result,workbookSnapshots.get(original));
  return result;
}
function cachedExternalLiteral(cell){
  const nodes=childrenNamed(cell,'v');
  if(nodes.length!==1||nodes[0].childElementCount)return;
  const value=nodes[0].textContent;
  if(value==null||value.length>32767)return;
  const kind=attr(cell,'t');
  if(kind==='str')return "'"+readExcelString(value);
  if(kind==='b'&&/^(?:0|1|true|false)$/i.test(value))return /^(?:true|1)$/i.test(value)?'TRUE':'FALSE';
  if(kind==='e'&&/^#(?:REF!|VALUE!|DIV\/0!|NUM!|NAME\?|N\/A|NULL!|SPILL!|CALC!|FIELD!)$/.test(value))return value;
  if((!kind||kind==='n')&&/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(value)&&Number.isFinite(+value))
    return String(+value);
}
// Only import cells addressed by this group. An unrelated sheet in the
// external cache can include private data from a different workbook.
function savedLinkSource(link,documents=new Map()){
  if(link.type!=='sheet')return;
  const data=workbookSnapshots.get(book)?.get(link.id);
  if(!data)return;
  if(!documents.has(data)){
    let doc;
    try{doc=xmlPart({part:data},'part')}catch{/* Mark the part unreadable. */}
    documents.set(data,doc);
  }
  const doc=documents.get(data);
  if(!doc)return;
  const root=doc.documentElement;
  if(root.localName!=='externalLink')return;
  if(childrenNamed(root,'externalBook').length!==1)return;
  const source=child(root,'externalBook');
  if(childrenNamed(source,'sheetNames').length!==1||childrenNamed(source,'sheetDataSet').length!==1)return;
  const items=childrenNamed(child(source,'sheetNames'),'sheetName');
  const matches=items.flatMap((node,i)=>readExcelString(attr(node,'val')).toUpperCase()===link.name.toUpperCase()?[i]:[]);
  if(matches.length!==1)return;
  const index=matches[0];
  const candidates=childrenNamed(child(source,'sheetDataSet'),'sheetData')
    .filter(el=>attr(el,'sheetId')===String(index));
  if(candidates.length!==1)return;
  const external=candidates[0];
  const cells=new Map(),seen=new Set(),ranges=[...link.regions.values()];
  let budget=4000000;
  for(const row of childrenNamed(external,'row'))for(const c of childrenNamed(row,'cell')){
    const addr=attr(c,'r').toUpperCase();
    if(!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(addr)||!isA1Address(addr))continue;
    if(!link.points.has(addr)){
      const [x,y]=position(addr);
      budget-=ranges.length;
      if(budget<0)return;
      if(!ranges.some(r=>inRect(x,y,r)))continue;
    }
    // A duplicate remains ambiguous even if one of the values is malformed.
    if(seen.has(addr)||seen.size>=blockLimit)return;
    seen.add(addr);
    const value=cachedExternalLiteral(c);
    if(value==null)continue;
    cells.set(addr,value);
  }
  if(!cells.size)return;
  const name=uniqueName('Saved '+link.id.slice(1,-1)+' '+link.name);
  return {name,refreshError:flag(external,'refreshError'),cells};
}
function reconnectWorkbookLink(link,local,snapshot){
  if(!link||!local)throw Error('Choose a local source.');
  const saved=local===snapshotChoice;
  if(saved&&!snapshot)throw Error('No saved values are available for this link.');
  const dest=saved?snapshot.name:local;
  change(()=>{
    if(saved){
      if(book.sheets.length>=maxSheets)throw Error('Make room for the source sheet first.');
      nameCheck(dest);
      const tab=sheet(dest,[]);
      for(const [addr,text] of snapshot.cells)put(tab,...position(addr),text);
      tab.notes={A1:'Saved values for '+link.id+link.name+'. This copy may be incomplete or out of date. It does not refresh.'};
      book.sheets.push(tab);
    }
    rewriteBook(value=>replaceWorkbookLink(link,dest,value));
  });
  notice('Reconnected '+link.name+' to '+dest+' · Undo to restore the external formulas.');
}
