"use strict";
function consolidatePanel(){
  const prior=current().consolidation;
  const area=prior?rect():analysisArea();
  const [l,t,r,d]=area;
  const sourceName=quoteSheet(current().name)+'!'+selectionAddress(area);
  const lines=textInput('Source ranges',prior?prior.ranges.map(s=>s.ref).join('\n'):sourceName,'textarea');
  lines.rows=4;lines.spellcheck=false;
  const op=selectInput('Function',consolidationOps,prior?.op||'sum');
  const top=checkBox('Top row',prior?.top??(t<d&&model.getCellType(book.index,t+1,r+1)===2));
  const left=checkBox('Left column',prior?.left??(l<r&&model.getCellType(book.index,d+1,l+1)===2));
  const link=checkBox('Create links to source data',prior?.link??true);
  const target=selectInput('Output',[['new','New worksheet'],['here','Current worksheet']]);
  const anchor=textInput('Top left cell',ref(a.x,a.y)),at=labelled('Top left cell',[anchor]);
  const preview=element('div'),metrics=element('small','analysis-size');
  preview.setAttribute('aria-live','polite');
  const ui=panel('Consolidate','Consolidate',submit);
  ui.dialog.classList.add('summary-panel','consolidate-panel');
  let draft=null;
  function reset(){
    draft=null;metrics.textContent='';preview.replaceChildren();ui.message.textContent='';
    at.hidden=target.value!=='here';
  }
  function build(){
    reset();
    const options={op:op.value,top:top.el.checked,left:left.el.checked,link:link.el.checked,lines:lines.value.split('\n')};
    const result=buildConsolidation(options);
    const {sample,width,height,sources,failures}=result;
    metrics.textContent=sources.length+' source'+(sources.length===1?'':'s')+' · '+height+' rows × '+width+' columns'+(failures?' · '+failures+' errors':'');
    preview.append(trialGrid(sample));
    draft=result;
  }
  function show(){
    try{build()}catch(e){ui.message.textContent=e.message}
  }
  function submit(){
    if(!draft)build();
    const loc=target.value==='here'?anchor.value.trim():'';
    if(target.value==='here'&&!loc)throw Error('Enter the top left cell.');
    placeAnalysis(draft.out,loc,{tool:'consolidation',sources:draft.sources});
  }
  const pick=selectInput('Add worksheet',book.sheets.map((s,i)=>[i,s.name+(s.hidden?' (hidden)':'')]),Math.min(book.index+1,book.sheets.length-1));
  const cells=textInput('Range to add',selectionAddress(area));
  const plus=action('Add range',()=>{
    try{
      const name=quoteSheet(book.sheets[+pick.value].name);
      const next=name+'!'+selectionAddress(rangeOf(cells.value));
      const list=lines.value.trim().split('\n').filter(Boolean);
      if(!list.includes(next))list.push(next);
      lines.value=list.join('\n');lines.scrollTop=lines.scrollHeight;
      if(+pick.value<book.sheets.length-1)pick.value=Number(pick.value)+1;
      show();
    }catch(e){ui.message.textContent=e.message}
  },'outline');
  ui.content.append(group(labelled('Function',[op]),labelled('Output',[target]),at),
    labelled('Source ranges · one per line',[lines]),group(pick,cells,plus),
    group(top.row,left.row),element('small','analysis-hint','Check labels to match categories across sheets. Clear both to combine by position.'),
    link.row,group(action('Preview',show,'outline'),metrics),preview);
  ui.content.oninput=e=>{if(![pick,cells].includes(e.target))reset()};
  ui.content.onchange=e=>{if([op,top.el,left.el,link.el,target].includes(e.target))show()};
  reset();ui.open(lines);
  if(lines.value.length<10000&&book.sheets.length<=64)show();
}
