'use strict';
// The local map owns the full comparison. Recipes and tool clients see a
// bounded projection and never receive source expressions, text or dates.
function rangeReviewLabel(item){
  return rangeChangeLabels[item.kind]+(item.newError?' · New error':item.clearedError?' · Error cleared':
    item.formulaChanged&&!item.valueChanged?(item.difference?' · Within tolerance':' · Same value'):'');
}
function rangeReviewSummary(row){
  return [row.inputs+' input edits',row.formulas+' formula edits',row.results+' changed results',
    row.newErrors+' new errors',row.clearedErrors+' cleared'].join(' · ');
}
function rangeSavedSummary({savedResults:{earlier,current}}){
  const pairs=[earlier,current],total=earlier.formulas+current.formulas;
  if(!total)return 'No formulas in either range.';
  const counts=key=>earlier[key]+current[key];
  if(counts('unavailable')===total)return 'Recalculated results. No saved Excel values to check.';
  const exact=pairs.map(s=>s.matched+'/'+s.formulas);
  const notes=['Exact saved results · Earlier '+exact[0]+' · Current '+exact[1]];
  for(const [key,label] of [['different','differ'],['close','close'],['unavailable','unavailable']])
    if(counts(key))notes.push(counts(key)+' '+label);
  return notes.join(' · ');
}
function rangeLiteral(item,latest){
  const value=latest?item.current:item.earlier;
  return value==null?changeLiteralLabel(item,latest):typeof value==='boolean'?(value?'TRUE':'FALSE'):String(value);
}
function rangeRecipe(data){
  const {range,rule,tolerance}=data;
  return {format:'khartoum.recipe/v1',steps:[{tool:'compare_range',args:{range,rule,show:'failed',...(data.requireSaved?{requireSaved:true}:{}),...(tolerance?{tolerance}:{})}}]};
}
function rangeReport(data,include){
  const tab=(...args)=>snapshotReportSheet({prefix:'Comparison',
    scope:data.range+'    /    '+rangeReviewRules[data.rule]+'    /    Absolute numeric tolerance '+data.tolerance,
    note:include?'Includes numbers and logical values. File names, text, dates, times and source expressions omitted.':
      'Addresses and counts only. File names, values and source expressions omitted.',
    empty:'No changes in the selected range.'},...args);
  const summary=tab('Summary','01    /    Worksheet comparison',
    ['Check','Cells','Passed','Failed','Changed','Inputs','Formulas','Results','Values','New errors','Cleared errors'],
    [176,85,85,85,94,90,94,90,90,119,135],
    [[rangeReviewRules[data.rule],data.checked,data.passed,data.failed,data.changed,data.inputs,data.formulas,
      data.results,data.changedValues,data.newErrors,data.clearedErrors]],
    'Results include recalculated cells and additional array outputs. Values count every typed value change.');
  const caches=tab('Saved','03    /    Original Excel results',
    ['File','Formula results','Exact','Close','Different','Unavailable','Strict check'],[200,128,126,120,145,160,162],
    ['earlier','current'].map((key,j)=>{
      const row=data.savedResults[key];
      return [j?'Current':'Earlier',row.formulas,row.matched,row.close,row.different,row.unavailable,data.requireSaved];
    }),
    'The comparison uses recalculated results. Close means within 1 part per billion of the larger magnitude or 1, whichever is greater.');
  const changes=tab('Changes','02    /    Changed positions',
    ['Cell','Change','Check','Value changed','New error','Cleared error','Numeric formula',...(include?['Earlier','Current','Difference']:[])],
    [208,172,116,141,107,132,154,...(include?[157,157,161]:[])],data.items.map(v=>[
      v.address,rangeChangeLabels[v.kind],v.passed?'Passed':'Review',v.valueChanged,v.newError,v.clearedError,v.numeric,
      ...(include?[v.earlier??rangeLiteral(v,false),v.current??rangeLiteral(v,true),v.difference??'']:[])]),
    'All changed cells, including changes allowed by the check. Numeric formula means a numeric result from a formula in both files.');
  return {name:'Worksheet comparison',sheets:[summary,changes,caches],index:0};
}
function agentRangePanel(ctx){
  const {scope,view,draft,run,mode,note,subtitle,bottom,message,ticket,signal}=ctx;
  const state=draft.rangeReview??={range:quoteSheet(current().name)+'!'+selectionAddress()};
  takeEarlierWorkbook(draft,state);
  const again=()=>mode('rangeCompare');
  const guard=()=>agentRequire(!signal.aborted&&draft.rangeReview===state&&sameAgentRevision(ticket),
    'The workbook changed. Start a new comparison.');
  if(draft.rangeTour){
    delete draft.rangeTour;
    const earlier=encoreWorkbook(true);
    state.baselineFile=changeBaselineFile(earlier,'Encore-Earlier');
    state.data=rangeReview({formulas:true},{range:state.range,includeValues:true},revisionWorkbook(earlier));
    state.focus='Settlement!E5';
  }
  if(state.data){guard();rangeReviewResults(ctx,state,guard);return}
  const box=textInput('Worksheet range',state.range);box.spellcheck=false;
  const rule=selectInput('Comparison rule',Object.entries(rangeReviewRules),state.rule||'unchanged');
  const tolerance=textInput('Numeric tolerance',state.tolerance??'0');
  const permission=checkBox('Compare formulas and visible values in this range in both workbooks.');
  const strict=checkBox('Require every formula result, including each array output, to match its saved Excel value exactly.',!!state.requireSaved);
  const pick=agentBaselinePicker(state,message,()=>{permission.el.checked=strict.el.checked=false});
  box.oninput=()=>{state.range=box.value;permission.el.checked=false};
  rule.onchange=()=>{state.rule=rule.value;delete state.show};
  tolerance.oninput=()=>state.tolerance=tolerance.value;
  const fields=group(agentField('Range on both sheets',box),agentField('Check',rule),agentField('Numeric tolerance',tolerance));
  fields.classList.add('wm-fields');
  view.append(subtitle('What changed in this range?'),
    note('Compare the same addresses with an earlier file. Find edited inputs, revised formulas and new results from unchanged formulas.'),
    fields,pick);
  if(['Encore','Encore-Minimum'].includes(book.name)&&!state.baselineFile){
    const sample=action('Use earlier Encore',()=>{
      state.baselineFile=changeBaselineFile(encoreWorkbook(true),'Encore-Earlier');
      again();
    },'outline','FileClock');
    view.append(sample);
  }
  view.append(note('Choose up to 4,096 visible cells. Include entire arrays and spills. Numeric tolerance is absolute. Dates, times and formulas are exact.'),
    permission.row,strict.row);
  const start=run('Compare range',async()=>{
    guard();
    const file=state.baselineFile;
    agentRequire(file,'Choose a baseline workbook for this comparison.');
    agentRequire(permission.el.checked,'Allow formula access before comparing versions.');
    const raw=box.value.trim(),range=raw.includes('!')?raw:quoteSheet(current().name)+'!'+raw;
    const {range:[l,t,r,d]}=scope.area(range);
    agentRequire((d-t+1)*(r-l+1)<=4096,'Choose one rectangular range with at most 4,096 cells.');
    const args={range,rule:rule.value,tolerance:agentNumber(tolerance.value),includeValues:true,requireSaved:strict.el.checked};
    agentRequire(args.tolerance>=0,'Use zero or a positive tolerance.');
    agentRequire(agentCheck(agentContracts.compare_range.inputSchema,args),'Check the range and comparison options.');
    const status=note('Reading the earlier file…');status.setAttribute('role','status');
    const stop=action('Stop',again,'outline','X');
    view.replaceChildren(subtitle('Comparing '+range),status);
    bottom('Recalculating local copies in Blood.',stop);stop.focus();
    try{
      const reference=await agentBaselineRead(file,{ticket,signal,guard});
      guard();
      const data=rangeReview({formulas:true},args,reference);
      Object.assign(state,{range:data.range,rule:data.rule,tolerance:data.tolerance,requireSaved:data.requireSaved,data,focus:null,include:false});
    }catch(error){
      if(signal.aborted)return;
      state.error=toolFailure(error).message;
    }
    if(!signal.aborted)again();
  },'primary','ArrowLeftRight');
  bottom('Both files stay local. For moved rows, compare records by ID.',
    action(state.fromAsk?'Back to Ask':'Back',()=>mode(state.fromAsk?'questions':'inspect'),'outline','ArrowLeft'),start);
  if(state.error){message.textContent=state.error;delete state.error}
}
