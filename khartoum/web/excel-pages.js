"use strict";
// Print_Area and Print_Titles are sheet-scoped Excel names. Keep the coordinates
// with their tab so renames, reordering and row edits can update them together.
const pageFields=['oddHeader','oddFooter','evenHeader','evenFooter','firstHeader','firstFooter'];
const defaultMargins={left:.35,right:.35,top:.45,bottom:.45,header:.2,footer:.2};
const pageSwitches=['differentFirst','differentOddEven','scaleWithDoc','alignWithMargins'];
function pageAxisRange(value,vertical){
  const raw=value.replaceAll('$','').toUpperCase().trim();
  const check=vertical?/^\d+(?::\d+)?$/:/^[A-Z]{1,3}(?::[A-Z]{1,3})?$/;
  if(!check.test(raw))throw Error(vertical?'Use row numbers such as 1:2.':'Use column letters such as A:B.');
  const ids=raw.split(':').map(v=>vertical?+v-1:position(v+'1')[0]);
  if(ids.some(i=>i<0||i>=(vertical?maxRows:maxCols)))throw Error('Print title outside the worksheet.');
  return [Math.min(...ids),Math.max(...ids)];
}
function pageRange(raw){
  const v=raw.trim().replaceAll('$','');
  if(/^\d+:\d+$/.test(v)){
    const [t,d]=pageAxisRange(v,true);return [0,t,maxCols-1,d];
  }
  if(/^[A-Z]+:[A-Z]+$/i.test(v)){
    const [l,r]=pageAxisRange(v,false);return [l,0,r,maxRows-1];
  }
  return rangeOf(v);
}
function pageRefParts(text,name){
  // The sheet prefix itself can contain commas, exclamation marks and quotes.
  const prefix=sheetPrefix(name),plain=name+'!',parts=[];
  let rest=text.trim().replace(/^=/,'');
  while(rest){
    const match=[prefix,plain].find(p=>rest.slice(0,p.length).toUpperCase()===p.toUpperCase());
    if(match)rest=rest.slice(match.length);
    const i=rest.indexOf(',');
    parts.push((i===-1?rest:rest.slice(0,i)).trim());
    if(i<0)break;
    rest=rest.slice(i+1).trim();
  }
  if(!parts.length)throw Error('Empty page reference.');
  return parts;
}
function readExcelPage(s,xml,wb,i,warnings,fitToPage){
  const page={},root=xml.documentElement;
  for(const el of descendants(wb,'definedName')){
    if(attr(el,'localSheetId')!==String(i))continue;
    const key=attr(el,'name').toLowerCase();
    if(!['_xlnm.print_area','_xlnm.print_titles'].includes(key))continue;
    try{
      const parts=pageRefParts(el.textContent,s.name);
      if(key.endsWith('area'))page.areas=parts.map(pageRange);
      else for(const part of parts){
        const rows=/^\$?\d/.test(part);
        page[rows?'rows':'columns']=pageAxisRange(part,rows);
      }
    }catch{warnings.add('A calculated or invalid print range could not be loaded.')}
  }
  const m=child(root,'pageMargins');
  if(m){
    const margins={...defaultMargins};
    for(const k of Object.keys(margins))if(m.hasAttribute(k)&&+attr(m,k)>=0&&+attr(m,k)<=100)margins[k]=+attr(m,k);
    if(Object.keys(margins).some(k=>margins[k]!==defaultMargins[k]))page.margins=margins;
  }
  const hf=child(root,'headerFooter'),headers={};
  for(const k of pageFields){
    const v=child(hf,k)?.textContent;
    if(v)headers[k]=v;
  }
  for(const key of pageSwitches)if(hf?.hasAttribute(key))headers[key]=flag(hf,key);
  if(Object.keys(headers).length)page.headers=headers;
  const opts=child(root,'printOptions'),setup=child(root,'pageSetup');
  for(const k of ['horizontalCentered','verticalCentered'])if(flag(opts,k))page[k]=true;
  if(['overThenDown','downThenOver'].includes(attr(setup,'pageOrder')))page.order=attr(setup,'pageOrder');
  if(flag(setup,'useFirstPageNumber')&&+attr(setup,'firstPageNumber')>0)page.first=+attr(setup,'firstPageNumber');
  const p=child(child(root,'sheetPr'),'pageSetUpPr');
  if(setup&&!(fitToPage??flag(p,'fitToPage')))s.print.fit='actual';
  const scale=+attr(setup,'scale');
  if(scale>=10&&scale<=400&&scale!==100)page.scale=scale;
  for(const [k,max] of [['rowBreaks',maxRows],['colBreaks',maxCols]]){
    const ids=childrenNamed(child(root,k),'brk').filter(b=>flag(b,'man')).map(b=>+attr(b,'id')).filter(n=>n>0&&n<max);
    if(ids.length)page[k]=Array.from(new Set(ids)).sort((a,b)=>a-b);
  }
  if(Object.keys(page).length)s.page=page;
}
function excelPageNames(){
  const out=[];
  for(const [i,s] of book.sheets.entries()){
    const p=s.page;if(!p)continue;
    const pre=sheetPrefix(s.name),titles=[];
    const axis=([a,b],rows)=>pre+'$'+(rows?a+1:col(a))+':$'+(rows?b+1:col(b));
    if(p.columns)titles.push(axis(p.columns,false));
    if(p.rows)titles.push(axis(p.rows,true));
    if(titles.length)out.push({name:'_xlnm.Print_Titles',i,text:titles.join(',')});
    if(p.areas?.length){
      const areas=p.areas.map(([l,t,r,d])=>{
        if(l===0&&r===maxCols-1)return axis([t,d],true);
        if(t===0&&d===maxRows-1)return axis([l,r],false);
        return pre+absolute(l,t)+':'+absolute(r,d);
      });
      out.push({name:'_xlnm.Print_Area',i,text:areas.join(',')});
    }
  }
  return out;
}
function writeExcelPage(s,xml,setup,margins,print){
  const p=s.page;if(!p)return;
  for(const k of Object.keys(defaultMargins))if(p.margins?.[k]!=null)margins.setAttribute(k,String(p.margins[k]));
  if(print){
    for(const k of ['horizontalCentered','verticalCentered'])if(p[k])print.setAttribute(k,'1');
    if(p.order)setup.setAttribute('pageOrder',p.order);
    if(p.scale&&s.print?.fit==='actual')setup.setAttribute('scale',String(p.scale));
  }
  if(p.first){setup.setAttribute('firstPageNumber',String(p.first));setup.setAttribute('useFirstPageNumber','1')}
  if(p.headers){
    const attrs={};
    for(const k of pageSwitches)if(p.headers[k]!=null)attrs[k]=p.headers[k]?1:0;
    const hf=sheetTag(xml,'headerFooter',attrs);
    for(const k of pageFields)if(p.headers[k])xmlChild(hf,k,{},p.headers[k]);
  }
  if(!print)return;
  for(const [tag,max] of [['rowBreaks',maxCols],['colBreaks',maxRows]]){
    const count=p[tag]?.length;if(!count)continue;
    const breaks=sheetTag(xml,tag,{count,manualBreakCount:count});
    for(const id of p[tag])xmlChild(breaks,'brk',{id,min:0,max:max-1,man:1});
  }
}
