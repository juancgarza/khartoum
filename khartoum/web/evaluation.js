"use strict";
// Run an isolated evaluation at the workbook's calculation time. The browser
// presents the engine's transcript and never executes formula fragments.
function auditId(i=book.index,x=a.x,y=a.y){return i*tabStride+y*maxCols+x}
function auditPoint(id){
  const i=Math.floor(id/tabStride),x=id%maxCols,y=Math.floor(id%tabStride/maxCols);
  const s=book.sheets[i],addr=ref(x,y);
  return {i,s,x,y,addr,label:sheetPrefix(s.name)+addr};
}
function auditSource(id){
  const {s,x,y}=auditPoint(id);
  if(!s||s.hidden)return '';
  const source=inputText(cellSource(x,y,s));
  return source.startsWith('=')?source:'';
}
function auditRequest(id,detail=false){
  const lines=model.sourceLines();
  lines.push('A\t'+(detail?'?':'')+id);
  return bloodResults(runBloodWorkbook(engine,lines.join('\n'),model.lastCalculation));
}
function formulaSteps(id,detail=false){
  const formula=auditSource(id);
  if(!formula)throw Error('Select a visible formula to evaluate.');
  const steps=[],events=[],reads=[];
  let clipped=false,last,operation;
  for(const item of auditRequest(id,detail)){
    if(item.type===20){reads.push([item.width,item.height]);continue}
    if(item.type===30){
      operation={operator:item.text,length:item.width};continue;
    }
    if(item.type===31){
      const [name,test]=JSON.parse(item.text);
      events.push({name,test,branch:item.height,depth:item.width});continue;
    }
    if(item.type===32){
      const [name,...args]=JSON.parse(item.text);
      operation={name,args};continue;
    }
    if(item.type===29){clipped=true;continue}
    if(item.type===27||item.type===28){
      const final=item.type===28;
      last={source:item.text,depth:item.width,target:item.height,final,values:[]};
      if(operation){Object.assign(last,operation);operation=null}
      steps.push(last);events.push(last);
    }else if(last)last.values.push(item);
  }
  if(!last?.final)throw Error('Missing formula result.');
  const prior=steps.at(-2);
  // An operation that produced the final result needs only one stop.
  if(prior&&last.source.trim()===prior.source&&JSON.stringify(last.values)===JSON.stringify(prior.values)){
    prior.final=true;
    steps.pop();events.pop();
  }
  locateAuditSteps(formula,steps);
  return {id,formula,steps,clipped,index:0,...(detail?{events,reads}:{})};
}
function stepText(item){
  if(item.type===0)return '(empty)';
  if(item.type===2)return '"'+item.text.replaceAll('"','""')+'"';
  return item.text;
}
function stepSummary(step){
  const {width:w,height:h}=step.values[0];
  if(w*h===1)return stepText(step.values[0]);
  let text='{';
  for(const [i,cell] of step.values.entries())text+=(i?i%w?', ':' ; ':'')+stepText(cell);
  return text+(w*h>step.values.length?', …':'')+'}';
}
// A transcript can contain repeated expressions, expanded definitions
// and only one side of IF. Mark a fragment only when its location is
// unambiguous. Do not highlight A1 in A10 or in a quoted label.
function locateAuditSteps(formula,steps){
  const inside=new Uint8Array(formula.length);
  for(const m of formula.matchAll(/"(?:[^"]|"")*"|'(?:[^']|'')*'!/g))
    inside.fill(1,m.index+1,m.index+m[0].length);
  const runs=new Map(),part=/[\p{L}\p{N}\p{M}_.\\$!]/u;
  for(const step of steps){
    if(!step.source)continue;
    if(!runs.has(step.source))runs.set(step.source,[]);
    runs.get(step.source).push(step);
  }
  for(const [text,items] of runs){
    const hits=[];
    for(let i=1;(i=formula.indexOf(text,i))>=0;i+=text.length){
      if(inside[i]||part.test(text[0])&&part.test(formula[i-1])||
          part.test(text.at(-1))&&part.test(formula[i+text.length]||''))continue;
      hits.push(i);
      if(hits.length>items.length)break;
    }
    if(hits.length===items.length)items.forEach((step,i)=>step.offset=hits[i]);
  }
}
function markExpression(code,formula,step){
  const text=step.source,i=step.offset;
  if(i==null||!text){code.textContent=formula;return}
  code.replaceChildren(formula.slice(0,i),element('mark','',text),formula.slice(i+text.length));
}
function evaluationPanel(initial=auditId()){
  const trail=[formulaSteps(initial)];
  const p=panel('Evaluate formula',null);
  p.dialog.classList.add('evaluate-panel');
  const path=element('div','audit-path'),meter=element('progress'),formula=element('code','audit-formula');
  meter.setAttribute('aria-label','Evaluation progress');
  const explanation=element('small'),log=element('div','audit-steps'),current=element('div','audit-current');
  current.setAttribute('aria-live','polite');
  const into=action('Step in',()=>{trail.push(formulaSteps(nextStep().target));draw()},'outline','ArrowDown');
  const out=action('Step out',()=>{trail.pop();active().index++;draw()},'outline','ArrowUp');
  const previous=button('Previous step','ChevronLeft',()=>{active().index--;draw()});
  const next=action('Evaluate',advance,'primary','Play');
  const restart=button('Restart evaluation','RotateCcw',()=>{trail.length=1;active().index=0;draw()});
  previous.type=restart.type='button';
  function active(){return trail.at(-1)}
  function nextStep(){return active().steps[active().index]}
  function advance(){
    if(nextStep()){active().index++;draw()}
    else if(trail.length>1)out.click();
    else restart.click();
  }
  function draw(){
    const state=active(),{steps,id,index}=state,step=nextStep(),done=!step;
    const display=step||steps.at(-1),result=display.values[0];
    path.replaceChildren();
    for(const [k,frame] of trail.entries()){
      if(k)path.append(iconSpan('ChevronRight'));
      const point=auditPoint(frame.id);
      const btn=action(point.s.name+'!'+point.addr,()=>{trail.length=k+1;draw()});
      btn.disabled=k===trail.length-1;
      path.append(btn);
    }
    meter.max=steps.length;meter.value=index;
    markExpression(formula,state.formula,display);
    const caption=done?'Result':'Step '+(index+1)+' of '+steps.length;
    const kind=result.width*result.height>1?result.height+' rows × '+result.width+' columns':
      ({0:'Empty',1:'Number',2:'Text',4:'Logical',16:'Error'})[result.type];
    current.replaceChildren(group(element('small','caption',caption),element('span','grow'),
      element('small','',done?kind:'Evaluating next')),element('code',done&&result.type===16?'fault':'',done?stepSummary(display):display.source||'(expression)'));
    if(done&&result.type===16)current.append(element('small','',errorsByValue[result.text]||'Formula error'));
    const others=step&&step.target<linkBase&&step.target>=0&&step.target<book.sheets.length*tabStride;
    into.disabled=!(others&&!trail.some(f=>f.id===step.target)&&trail.length<32&&auditSource(step.target));
    out.disabled=trail.length===1;
    previous.disabled=index===0;
    next.lastChild.textContent=done?trail.length===1?'Restart':'Return':'Evaluate';
    next.setAttribute('aria-label',next.lastChild.textContent);
    if(p.dialog.open&&!p.dialog.contains(document.activeElement))next.focus({preventScroll:true});
    log.replaceChildren();
    for(let j=Math.max(index-64,0);j<index;j++){
      const item=steps[j],row=element('div','audit-step');
      row.append(element('span','',j+1),element('code','',item.source),iconSpan('ArrowRight'),
        element('code',item.values[0].type===16?'fault':'',stepSummary(item)));
      log.append(row);
    }
    log.hidden=!index;
    log.scrollTop=log.scrollHeight;
    explanation.textContent=state.clipped?'Showing the first steps and final result.':
      model.pendingCalculation?.size?'This preview recalculates pending values without changing your workbook.':
      'Runs in Blood at the last calculation time. Step into a referenced formula to follow it.';
  }
  p.content.append(path,formula,meter,log,current,group(into,out),explanation);
  p.footer.lastChild.textContent='Close';
  p.footer.prepend(restart,previous);p.footer.append(next);
  p.form.onkeydown=e=>{
    if(e.key==='ArrowRight'||e.key==='ArrowLeft'){
      e.preventDefault();(e.key==='ArrowRight'?next:previous).click();
    }
  };
  draw();p.open(next);
}
