"use strict";
// Keep existing protection settings opaque. No password material is ever
// entered into the calculation protocol, prompts, logs or diagnostics.
const protectionKeys=['password','algorithmName','hashValue','saltValue','spinCount'];
const workbookKeys=['workbookPassword','workbookAlgorithmName','workbookHashValue','workbookSaltValue','workbookSpinCount',
  'revisionsPassword','revisionsAlgorithmName','revisionsHashValue','revisionsSaltValue','revisionsSpinCount'];
const structureFlags=['lockStructure','lockWindows','lockRevision'];
const protectedRangeKeys=['name','sqref','securityDescriptor',...protectionKeys];
function protectionAttributes(node,strings,flags=[]){
  const o={};
  for(const key of strings)if(node.hasAttribute(key))o[key]=attr(node,key);
  for(const key of flags)if(node.hasAttribute(key))o[key]=flag(node,key);
  return o;
}
function protectionXML(o,strings,flags=[]){
  const attrs={};
  for(const key of strings)if(o[key]!=null)attrs[key]=o[key];
  for(const key of flags)if(o[key]!=null)attrs[key]=o[key]?1:0;
  return attrs;
}
function readProtection(s,xml,styles){
  const root=xml.documentElement,node=child(root,'sheetProtection');
  if(node){
    s.protection=protectionAttributes(node,protectionKeys,Object.keys(sheetRestrictions));
    if(s.chartSheet){
      s.protection.sheet=flag(node,'content')||flag(node,'objects');
      s.protection.objects=flag(node,'objects');
      s.protection.content=flag(node,'content');
    }
  }
  const exceptions=childrenNamed(child(root,'protectedRanges'),'protectedRange');
  if(exceptions.length)s.protectedRanges=exceptions.map(el=>protectionAttributes(el,protectedRangeKeys));
  for(const el of childrenNamed(child(root,'cols'),'col')){
    if(!el.hasAttribute('style'))continue;
    const st=styles[+attr(el,'style')];
    if(!st||!Object.keys(st).length)continue;
    const lo=Math.max(0,+attr(el,'min')-1),hi=Math.min(maxCols,+attr(el,'max'));
    for(let x=lo;x<hi;x++)(s.columnStyles??={})[x]=st;
  }
  for(const row of childrenNamed(child(root,'sheetData'),'row')){
    if(!row.hasAttribute('s'))continue;
    const st=styles[+attr(row,'s')],y=+attr(row,'r')-1;
    if(y>=0&&y<maxRows&&st&&Object.keys(st).length)(s.rowStyles??={})[y]=st;
  }
}
function writeProtection({s,xml}){
  if(s.protection)sheetTag(xml,'sheetProtection',protectionXML(s.protection,protectionKeys,Object.keys(sheetRestrictions)));
  if(s.protectedRanges?.length){
    const allowed=sheetTag(xml,'protectedRanges');
    for(const r of s.protectedRanges)xmlChild(allowed,'protectedRange',protectionXML(r,protectedRangeKeys));
  }
}
function readLockStyle(xf,st){
  const lock=child(xf,'protection');
  if(!lock||['0','false'].includes(attr(xf,'applyProtection')))return;
  st.locked=!lock.hasAttribute('locked')||flag(lock,'locked');
  if(flag(lock,'hidden'))st.hideFormula=true;
}
function writeLockStyle(xf,st){
  if(st.locked==null&&!st.hideFormula)return;
  xf.setAttribute('applyProtection','1');
  xmlChild(xf,'protection',{locked:st.locked===false?0:1,hidden:st.hideFormula?1:0});
}
function cellInfoRecords(lines,m,i){
  const s=m.layouts?.[i];
  if(!s||!s.protection?.sheet&&!m.readsFormats)return;
  function send(prefix,key,st,override=false){
    const align=({left:1,right:2,center:3,fill:4})[st.align]||0;
    const flags=align*10+Number(st.locked===false)+(s.protection?.sheet&&st.hideFormula?2:0);
    if(flags||override||typeof st.locked==='boolean')lines.push(prefix+key+'\t'+flags);
  }
  if(s.normal&&(s.normal.align||s.normal.locked===false||s.normal.hideFormula)){
    for(let x=0;x<maxCols;x++)if(!s.columnStyles?.[x])send('OC',i*maxCols+x,s.normal);
  }
  for(const [id,st] of Object.entries(s.columnStyles||{}))send('OC',i*maxCols+Number(id),st);
  for(const [id,st] of Object.entries(s.rowStyles||{}))send('OR',i*maxRows+Number(id),st,!!s.columnStyles);
  if(m.readsFormats&&s.excelGrid){
    // The sheet default includes a five-pixel margin. baseColWidth
    // already excludes it. Use the same digit width as the XLSX reader.
    const {baseColWidth=8,defaultColWidth}=s.excelGrid;
    const chars=defaultColWidth==null?baseColWidth:Math.round((Math.round(defaultColWidth*9)-5)/9);
    lines.push('OD'+i+'\t'+Math.max(0,Math.min(255,chars)));
  }
  if(m.readsFormats)for(const [id,width] of Object.entries(s.widths||{}))
    lines.push('OW'+(i*maxCols+Number(id))+'\t'+(Math.min(255,Math.round(width/9))+1));
  for(const [addr,st] of Object.entries(m.styles?.[i]||{})){
    const [x,y]=position(addr);
    const inherited=s.rowStyles?.[y]||s.columnStyles?.[x]||(s.normal?.align||s.normal?.locked===false||s.normal?.hideFormula?s.normal:null);
    send('O',i*tabStride+cellKey(y+1,x+1),inherited?
      {...st,locked:st.locked??inherited.locked,hideFormula:st.hideFormula??inherited.hideFormula}:st,!!inherited);
  }
}
