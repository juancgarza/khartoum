"use strict";
// Runs cover the entire literal, using selectionEnd's UTF-16 units. Store a
// single copy of the text in rows, so Blood reads an ordinary scalar string.
const runBooleans={bold:'b',italic:'i',strike:'strike',outline:'outline',shadow:'shadow',condense:'condense',extend:'extend'};
const runUnderline=['single','double','singleAccounting','doubleAccounting'];
const runScripts=['baseline','superscript','subscript'];
function validRunStyle(style,maxSize=409){
  if(!style||typeof style!=='object'||Array.isArray(style))return false;
  return Object.entries(style).every(([k,v])=>{
    if(Object.hasOwn(runBooleans,k))return typeof v==='boolean';
    if(k==='underline')return typeof v==='boolean'||runUnderline.includes(v);
    if(k==='script')return runScripts.includes(v);
    if(k==='size')return Number.isFinite(v)&&v>=1&&v<=maxSize;
    if(k==='color')return typeof v==='string'&&/^#[a-f0-9]{6}$/i.test(v);
    if(k==='font')return typeof v==='string'&&v.length>0&&v.length<=255&&!/[\0-\x1f]/.test(v);
    if(k==='scheme')return ['major','minor','none'].includes(v);
    if(k==='family'||k==='charset')return Number.isInteger(v)&&v>=0&&v<=255;
    return false;
  });
}
function runBoundary(text,n){
  return Number.isInteger(n)&&n>=0&&n<=text.length&&!(text.charCodeAt(n)>=0xdc00&&text.charCodeAt(n)<=0xdfff);
}
function validTextRuns(text,runs,maxSize){
  if(!Array.isArray(runs)||!text||runs.length>32767)return false;
  let last=0;
  for(const part of runs){
    if(!part||!runBoundary(text,part.end)||part.end<=last||!validRunStyle(part.style,maxSize))return false;
    last=part.end;
  }
  return last===text.length;
}
function validateTextRuns(s){
  if(s.runs==null)return;
  if(typeof s.runs!=='object'||Array.isArray(s.runs))throw Error('Invalid text formats.');
  for(const [addr,runs] of Object.entries(s.runs)){
    const [x,y]=position(addr),text=inputText(s.rows[y]?.[x]||'');
    if(x>=maxCols||y>=maxRows||text.startsWith('=')||!validTextRuns(text.replace(/^'/,''),runs))
      throw Error('Invalid rich text at '+addr+'.');
  }
}
function setTextRuns(x,y,runs){
  const s=current(),id=ref(x,y);
  if(runs?.some(r=>Object.keys(r.style).length))(s.runs??={})[id]=structuredClone(runs);
  else if(s.runs)delete s.runs[id];
}
function pushTextRun(out,end,style){
  const last=out.at(-1);
  if(end<=(last?.end||0))return;
  if(last&&JSON.stringify(last.style)===JSON.stringify(style))last.end=end;
  else out.push({end,style});
}
function sliceTextRuns(runs,start,end,out=[],offset=0){
  let at=0;
  for(const run of runs){
    if(run.end>start&&at<end)pushTextRun(out,Math.min(run.end,end)-start+offset,run.style);
    if(run.end>=end)break;
    at=run.end;
  }
  return out;
}
function spliceTextRuns(previous,next,runs,insert){
  if(!next)return [];
  if(!runs?.length||!previous)return [{end:next.length,style:insert||{}}];
  let a=0;
  while(a<previous.length&&a<next.length&&previous[a]===next[a])a++;
  if(a&&!runBoundary(previous,a))a--;
  let b=previous.length,c=next.length;
  while(b>a&&c>a&&previous[b-1]===next[c-1]){b--;c--}
  if(!runBoundary(previous,b)){b++;c++}
  const out=sliceTextRuns(runs,0,a);
  const pick=b===a&&a?a-1:a;
  if(c>a)pushTextRun(out,c,insert??runs.find(r=>r.end>pick)?.style??{});
  return sliceTextRuns(runs,b,previous.length,out,c);
}
function patchTextRuns(runs,start,end,patch){
  const out=sliceTextRuns(runs,0,start);
  for(const run of sliceTextRuns(runs,start,end)){
    const style=patch?{...run.style,...patch}:{};
    for(const k of Object.keys(style))if(style[k]==null)delete style[k];
    pushTextRun(out,start+run.end,style);
  }
  return sliceTextRuns(runs,end,runs.at(-1)?.end||0,out,end);
}
function changeRunDefaults(x,y,patch){
  const runs=current().runs?.[ref(x,y)];
  if(!runs)return;
  const remove={};
  for(const k of ['bold','italic','strike','underline','color','size','font'])if(k in patch)remove[k]=null;
  if('font' in remove){remove.family=null;remove.charset=null;remove.scheme=null}
  if(Object.keys(remove).length)setTextRuns(x,y,patchTextRuns(runs,0,runs.at(-1).end,remove));
}
function paintTextRuns(span,text,runs,st={},printing=false){
  span.replaceChildren();
  let start=0;
  for(const {end,style} of runs){
    const r=element('span','rich-run',text.slice(start,end)),css=r.style;
    if(style.bold!=null)css.fontWeight=style.bold?'700':'400';
    if(style.italic!=null)css.fontStyle=style.italic?'italic':'normal';
    if(style.font)css.fontFamily=style.font;
    if(style.color)css.color=printing?style.color:displayColor(style.color,st.bg);
    const u=style.underline??st.underline;
    css.textDecorationLine=[u?'underline':'',(style.strike??st.strike)?'line-through':''].join(' ').trim()||'none';
    if(u==='double'||u==='doubleAccounting')css.textDecorationStyle='double';
    if(style.script&&style.script!=='baseline'){
      css.verticalAlign=style.script==='superscript'?'super':'sub';
      css.fontSize=style.size?style.size*.74+'px':'.74em';
    }else if(style.size)css.fontSize=style.size+'px';
    if(style.shadow)css.textShadow='1px 1px 1px var(--shadow)';
    if(style.outline)css.webkitTextStroke='.5px currentColor';
    span.append(r);start=end;
  }
}
function commitCellText(x,y,value){
  const runs=current().runs?.[ref(x,y)],old=raw(x,y);
  set(x,y,value);
  if(!runs||!value||value===old||inputText(value).startsWith('='))return;
  const cell=model.getCell(book.index,y+1,x+1);
  if(!value.startsWith("'")&&excelLiteral(value)!==value)return;
  const prior=cell?.text??old.replace(/^'/,'');
  setTextRuns(x,y,spliceTextRuns(prior,value.replace(/^'/,''),runs));
}
