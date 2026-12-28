"use strict";
function solverPanel(){
  let prior,error;
  try{prior=savedSolver()}catch(e){error=e.message}
  const active=ref(a.x,a.y),isFormula=model.getCellContent(book.index,a.y+1,a.x+1).startsWith('=');
  const init=prior||{objective:isFormula?active:'',direction:1,goal:'0',
    changing:isFormula?suggestedInput(a.x,a.y):selectionAddress(),nonnegative:true,constraints:[]};
  const p=panel('Solver','Solve',submit);
  p.dialog.classList.add('solver-panel');
  const objective=textInput('Set objective',init.objective),direction=selectInput('Optimize',solverDirections,init.direction);
  objective.placeholder='Formula cell';
  const goal=textInput('Target value',init.goal),changing=textInput('By changing cells',init.changing);
  changing.placeholder='B2:D2, F2';
  const target=labelled('Target value',[goal]);
  const nonnegative=checkBox('Make variables nonnegative',init.nonnegative);
  const relax=checkBox('Ignore integer constraints',init.relax);
  const keep=checkBox('Save model on this sheet',true),report=checkBox('Create answer report');
  const scenario=checkBox('Save values as a scenario'),name=textInput('Scenario name','Solver result');
  const list=element('div','solver-constraints'),preview=element('div','solver-preview'),params=element('div','solver-settings');
  const rows=[];
  const desc=element('p');
  const methods=[['2','Simplex LP'],['1','Nonlinear · SQP']];
  if(init.method&&!methods.some(([id])=>id===init.method))methods.unshift([init.method,'Unsupported Excel method']);
  const method=selectInput('Solving method',methods,init.method||'2');
  const derivatives=selectInput('Derivatives',[[2,'Central'],[1,'Forward']],init.forward?1:2);
  const starts=textInput('Starting points',init.starts??1,'number'),iterations=textInput('Iterations',init.iterations??200,'number');
  for(const [field,max] of [[starts,16],[iterations,500]])Object.assign(field,{min:1,max,step:1});
  const smooth=group(labelled('Derivatives',[derivatives]),labelled('Starting points',[starts]),labelled('Iterations',[iterations]));
  smooth.classList.add('solver-smooth');
  const heading=group(element('strong','','Constraints'),element('div','grow'),action('Add constraint',()=>addRow(null,true),'outline','Plus'));
  const save=action('Save model',saveOnly,'outline');
  const back=action('Edit model',edit,'outline');
  const stop=action('Stop',()=>controller?.abort(),'outline');
  const saved=element('small','solver-tag',prior?'Saved on '+current().name:'Simplex LP');
  const fixed=group(labelled('Solving method',[method]),element('div','grow'),saved);
  if(!prior)saved.hidden=true;
  let draft=null,controller;
  const cellField=(control,i,label)=>{
    control.setAttribute('aria-label',label+' '+(i+1));
    control.title=label+' '+(i+1);
  };
  function refresh(){
    target.hidden=goal.disabled=+direction.value!==3;
    smooth.hidden=starts.disabled=iterations.disabled=method.value!=='1';
    desc.textContent=error||(method.value==='1'?
      'Use smooth formulas. More starting points can help find a better local solution. Preview before applying.':
      method.value==='2'?'Use linear formulas. Preview the result before applying it.':
        'Select a supported method before solving or saving this model.');
    let integer=false;
    rows.forEach(({left,relation,right,remove,hint},i)=>{
      const discrete=+relation.value>3;
      right.hidden=discrete;hint.hidden=!discrete;
      hint.textContent=+relation.value===5?'0 or 1':'Whole numbers';
      cellField(left,i,'Constraint cells');cellField(relation,i,'Comparison');
      cellField(right,i,'Limit');cellField(remove,i,'Remove constraint');
      integer||=discrete;
    });
    relax.row.hidden=!integer;
    name.hidden=!scenario.el.checked;
  }
  function addRow(values,focus=false){
    const left=textInput('Constraint cells',values?.left||''),relation=selectInput('Comparison',solverRelations,values?.relation||1);
    const right=textInput('Limit',values?.right||''),hint=element('small','');
    left.placeholder='Cell or range';right.placeholder='Value or range';
    const line=element('div','solver-rule');
    const remove=button('Remove constraint','Trash2',()=>{
      const i=rows.indexOf(row);rows.splice(i,1);line.remove();refresh();
      (rows[Math.min(i,rows.length-1)]?.left||heading.lastChild).focus();
    });
    remove.type='button';
    const row={left,relation,right,hint,remove};rows.push(row);
    line.append(left,relation,right,hint,remove);list.append(line);
    refresh();if(focus)left.focus();
  }
  function options(){
    return {method:method.value,starts:+starts.value,iterations:+iterations.value,forward:derivatives.value==='1',
      objective:objective.value.trim(),direction:+direction.value,goal:goal.value,changing:changing.value,
      nonnegative:nonnegative.el.checked,relax:!relax.row.hidden&&relax.el.checked,
      constraints:rows.map(r=>({left:r.left.value.trim(),relation:+r.relation.value,right:r.right.value.trim()}))};
  }
  function saveOnly(){
    try{
      const spec=prepareSolver(options());
      change(()=>setSolverNames(spec));
      p.dialog.close();notice('Solver model saved on '+current().name);
    }catch(e){p.message.textContent=e.message}
  }
  function edit(){
    draft=null;
    preview.replaceChildren();preview.hidden=true;params.hidden=false;
    save.hidden=false;
    stop.hidden=back.hidden=true;
    p.message.textContent='';p.ok.textContent='Solve';
    p.heading.textContent='Solver';p.dialog.scrollTop=0;
    if(p.dialog.open)objective.focus();
  }
  function results(result){
    const {spec,trial,answer,details}=result,output=spec.objective;
    const text=(calc,c)=>solverPreview(calc,c,answer)||'Blank';
    const summary=element('div','solver-result');
    summary.append(element('small','',output.label+' · '+solverDirections.find(([k])=>k===spec.task.direction)[1]),
      element('strong','',text(trial,output)),element('small','','Previous value '+text(model,output)));
    if(answer.nonlinear)summary.querySelector('strong').title=String(answer.value);
    const meta=(answer.nonlinear?(spec.task.direction===3?'Target reached':'Local solution')+' · ': '')+
      spec.inputs.length+' changing cell'+(spec.inputs.length===1?'':'s')+' · '+solverProgress(answer);
    const changes=[['Cell','Current','Proposed','Domain']];
    spec.inputs.forEach((c,i)=>changes.push([c.address,text(model,c),text(trial,c),['Continuous','Integer','Binary'][spec.task.domains[i]]]));
    const usage=[['Constraint','Final','Limit','Slack']];
    details.forEach(c=>usage.push([c.label+' '+solverLabel(c.relation)+' '+(c.other??c.limit),
      solverDisplay(c.value),solverDisplay(c.limit),c.binding?'Binding':solverDisplay(c.slack)]));
    preview.append(summary,element('small','',meta),trialGrid(changes));
    if(details.length)preview.append(trialGrid(usage));
    if(answer.dual)preview.append(element('small','','The answer report includes reduced costs and shadow prices.'));
    const controls=group(keep.row,report.row);
    scenario.row.hidden=spec.inputs.length>32;
    if(scenario.row.hidden)scenario.el.checked=false;
    const scenarioRow=group(scenario.row,name);
    scenarioRow.hidden=scenario.row.hidden;
    preview.append(controls,scenarioRow);
    refresh();preview.hidden=false;params.hidden=true;
    p.heading.textContent='Solver results';
    p.ok.textContent='Apply solution';p.dialog.scrollTop=0;
    save.hidden=true;back.hidden=false;
    draft=result;p.ok.focus();
  }
  async function submit(){
    if(draft){
      const value=scenario.el.checked?name.value.trim():'';
      if(scenario.el.checked&&!value)throw Error('Name the scenario.');
      applySolver(draft,{save:keep.el.checked,report:report.el.checked,scenario:value});
      return true;
    }
    const data=options();
    controller=new AbortController();
    p.ok.textContent='Solving…';params.inert=true;save.hidden=true;stop.hidden=false;
    try{
      const result=await solverTrial(data,controller.signal);
      if(p.dialog.open&&!controller.signal.aborted)results(result);
    }finally{
      controller=null;stop.hidden=true;params.inert=false;
      if(!draft){p.ok.textContent='Solve';save.hidden=false}
    }
    return false;
  }
  const controls=group(nonnegative.row,relax.row);
  controls.classList.add('solver-checkboxes');
  params.append(fixed,group(labelled('Set objective',[objective]),labelled('Optimize',[direction]),target),
    labelled('By changing cells',[changing]),heading,list,controls,smooth,desc);
  p.footer.prepend(save,back,stop);
  p.dialog.addEventListener('close',()=>controller?.abort());
  p.content.append(params,preview);
  for(const r of init.constraints.length?init.constraints:[null])addRow(r);
  p.content.oninput=()=>{p.message.textContent='';refresh()};
  edit();refresh();
  p.open(objective.value?changing:objective);
}
function solverDisplay(n){return Number(n.toPrecision(11)).toLocaleString('en-US',{maximumSignificantDigits:11})}
