"use strict";
function auditMenu(el){
  popup(el,[
    ['Trace precedents',()=>traceCell('precedents'),'ArrowLeft'],
    ['Trace dependents',()=>traceCell('dependents'),'ArrowRight'],
    ['Worksheet relationships…',worksheetRelationships,'Link2'],
    ['Inspect spill…',inspectSpill,'Grid2X2'],
    ['Error checking…',errorChecking,'ListChecks'],
    ['Trace error',()=>traceCell('error'),'CircleAlert'],
    ['Remove arrows',clearArrows,'X'],
    ['Watch window',watchWindow,'Eye'],
    ['Watch selection',watchSelection,'BookmarkPlus'],
    ['Explain formula…',()=>openExplanation(),'BookOpenText'],
    ['Evaluate formula…',()=>evaluationPanel(),'Play'],
    ['Inspect cell…',inspectFormula,'SearchCode'],
    ['Calculation options…',calculationPanel,'RefreshCw'],
    ['Compatibility version…',()=>compatibilityVersionPanel(),'Type'],
    [current().showFormulas?'Show results':'Show formulas',toggleFormulaDisplay,'SquareFunction']
  ]);
}

const ignoredFlags=['evalError','twoDigitTextYear','numberStoredAsText','formula','formulaRange','unlockedFormula','emptyCellReference','listDataValidation','calculatedColumn'];
function validateAuditSettings(s){
  const bad=()=>{throw Error('Invalid formula auditing settings.')};
  if(s.watches!=null){
    if(typeof s.watches!=='object'||Array.isArray(s.watches))bad();
    for(const [addr,on] of Object.entries(s.watches)){
      const [x,y]=position(addr);
      if(x>=maxCols||y>=maxRows||on!==true)bad();
    }
  }
  if(s.ignoredErrors!=null){
    if(!Array.isArray(s.ignoredErrors))bad();
    for(const {range,flags} of s.ignoredErrors){
      if(!Array.isArray(range)||range.length!==4||!Array.isArray(flags)||!flags.length||flags.some(f=>!ignoredFlags.includes(f)))bad();
      safeArea(...range,tabStride);
    }
  }
}
function readAuditSettings(s,xml,warnings){
  for(const watch of childrenNamed(child(xml.documentElement,'cellWatches'),'cellWatch')){
    try{
      const [x,y,r,d]=rangeOf(attr(watch,'r'));
      if(x!==r||y!==d)throw Error();
      (s.watches??={})[ref(x,y)]=true;
    }catch{warnings.add('invalid watch addresses')}
  }
  for(const rule of childrenNamed(child(xml.documentElement,'ignoredErrors'),'ignoredError')){
    const flags=ignoredFlags.filter(k=>flag(rule,k));
    if(!flags.length)continue;
    for(const addr of attr(rule,'sqref').trim().split(/\s+/)){
      try{(s.ignoredErrors??=[]).push({range:rangeOf(addr),flags})}
      catch{warnings.add('invalid ignored error ranges')}
    }
  }
}
function writeAuditSettings({s,xml}){
  const watches=Object.keys(s.watches||{});
  if(watches.length){
    const list=sheetTag(xml,'cellWatches');
    for(const r of watches)xmlChild(list,'cellWatch',{r});
  }
  if(s.ignoredErrors?.length){
    const list=sheetTag(xml,'ignoredErrors');
    const groups=new Map();
    for(const {flags,range} of s.ignoredErrors){
      const key=flags.join(' ');
      if(!groups.has(key))groups.set(key,[]);
      groups.get(key).push(selectionAddress(range));
    }
    for(const [keys,addresses] of groups){
      const attrs=Object.fromEntries(keys.split(' ').map(k=>[k,1]));
      for(let n=0;n<addresses.length;n+=512)
        xmlChild(list,'ignoredError',{sqref:addresses.slice(n,n+512).join(' '),...attrs});
    }
  }
}
function jumpAuditCell(id){
  const {label,s,x,y}=auditPoint(id);
  if(s.hidden||!selectableCell(s,x,y))throw Error('This cell is unavailable.');
  goTo(label);focusGrid();
}
function sheetTool(title,kind,dispose){
  const tool=element('aside','floating sheet-tool '+kind),heading=element('h2','',title);
  tool.setAttribute('aria-label',title);
  function close(){window.removeEventListener('resize',fit);tool.remove();dispose();focusGrid()}
  const content=element('div','tool-body');
  const hide=button('Collapse '+title,'Minus',()=>{
    const collapse=!content.hidden;
    content.hidden=collapse;hide.innerHTML=icon(collapse?'Plus':'Minus');
    hide.setAttribute('aria-label',(collapse?'Expand ':'Collapse ')+title);
    hide.setAttribute('aria-expanded',String(!collapse));fit();
  });
  hide.setAttribute('aria-expanded','true');
  const head=group(iconSpan('GripVertical'),heading,flexSpace(),hide,button('Close '+title,'X',close));
  head.classList.add('tool-head');
  tool.append(head,content);$('app').append(tool);
  const place=(x,y)=>{
    tool.style.left=Math.max(4,Math.min(innerWidth-tool.offsetWidth-4,x))+'px';
    tool.style.top=Math.max(4,Math.min(innerHeight-tool.offsetHeight-4,y))+'px';
    tool.style.bottom=tool.style.right='auto';
  };
  function fit(){
    if(!tool.style.top)return;
    const r=tool.getBoundingClientRect();place(r.left,r.top);
  }
  head.onpointerdown=e=>{
    if(e.button||e.target.closest('button'))return;
    const r=tool.getBoundingClientRect(),x=e.clientX-r.left,y=e.clientY-r.top;
    head.setPointerCapture(e.pointerId);
    head.onpointermove=ev=>place(ev.clientX-x,ev.clientY-y);
    head.onlostpointercapture=()=>{head.onpointermove=null};
    e.preventDefault();
  };
  tool.onkeydown=e=>{if(e.key==='Escape'){e.preventDefault();close()}};
  window.addEventListener('resize',fit);
  return {tool,content,head,close,fit,expand:()=>{if(content.hidden)hide.click()}};
}
