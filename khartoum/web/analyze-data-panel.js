'use strict';
function analysisSources(){
  const sources=[];
  let selection;
  try{
    selection=profileRangeSelection();
    if(selection.available)sources.push({title:selection.title,read:()=>selection});
  }catch(e){
    if(activeAreas()||current().chartSheet||a.x!==b.x||a.y!==b.y)throw e;
  }
  for(const [i,s] of book.sheets.entries())if(!s.hidden&&!s.chartSheet){
    for(const table of s.tables||[]){
      if(table===selection?.table&&sources.length)continue;
      sources.push({title:table.name+' · '+s.name,read:()=>profileSheetSource(i,table.range,{table})});
    }
  }
  if(!sources.length)throw Error('Choose a table or a range with a header and data rows.');
  return sources;
}
function analysisRecipe(data,args){
  const input=data.input,table=input.table;
  if(input.range[2]-input.range[0]>=64)throw Error('Use up to 64 columns for a recipe.');
  const reference=table?{table:table.name}:{range:sheetPrefix(book.sheets[input.i].name)+selectionAddress(input.range)};
  const {format,validate}=agentSession().recipes;
  const job={format,steps:[{tool:'summarize',args:{...reference,...args}}]};
  validate(job);
  download('Analysis.khrecipe.json',JSON.stringify(job,null,2)+'\n','application/json');
}
function analyzeDataPanel(){
  openAnalysisChoices(analysisSources());
}
// Start from the same source and aggregation the operator already reviewed.
// A question can name a different table than the one under the cursor.
function openAnalysisChoices(choices,initial){
  const owner=book,original=model,clock=model.lastCalculation;
  const {dialog,form,heading,content,footer,open,message}=panel('Analyze data',null);
  dialog.classList.add('analyze-data');
  const source=selectInput('Analyze source',choices.map((s,i)=>[i,s.title]),0);
  source.className='ad-source';heading.after(source);
  const status=element('small','ad-status');
  status.setAttribute('role','status');
  const ask=textInput('Ask about the data');
  ask.placeholder='Ask a question using column names';ask.maxLength=1000;ask.spellcheck=false;
  const submit=action('Ask',askQuestion,'primary','ArrowRight');
  const prompts=element('div','ad-prompts'),question=element('div','ad-ask');
  question.append(ask,submit);
  const options=element('div','ad-options'),output=element('div','ad-output');
  const select=(name,values={})=>{
    const el=selectInput(name,Object.entries(values));
    options.append(agentField(name,el));return el;
  };
  const aggregate=select('Calculate',analysisOps),field=select('Value'),by=select('Group by'),
    period=select('Period',analysisPeriods),order=select('Sort',analysisOrders),
    kind=select('Chart',{bar:'Bar',line:'Line',column:'Column'});
  const intro=element('div','ad-intro');intro.append(question,prompts,options);
  const help=element('details','aw-more');
  help.append(element('summary','','Question examples'),element('p','ad-help',
    'Use headings from your data. Try “Gross by Section”, “Average Price by Section”, “Top 3 Section by Seats” or “Rows by month of Date”. '+
    'Add a filter with “where Section = Circle”. Put a heading in brackets if it contains “by”. English and Spanish question patterns are supported.'));
  intro.append(help);content.append(intro,output);
  const recipe=action('Save recipe',()=>perform(()=>analysisRecipe(data,args)),'outline','FileDown');
  const freeze=action('Insert snapshot',()=>insert(false),'outline','ChartColumn');
  const live=action('Insert PivotTable',()=>insert(true),'primary','Table2');
  footer.replaceChildren(status,recipe,freeze,live);
  let data,profiles,types,args,plan,result,controller,sourceRevision=0,task=0;
  function currentSource(){
    if(book!==owner||original!==model||model.lastCalculation!==clock||refreshingQueries)
      throw Error('The workbook changed. Reopen Analyze data to update the source.');
  }
  function reset(text){
    controller?.abort();task++;
    plan=result=null;recipe.disabled=live.disabled=freeze.disabled=true;
    message.textContent='';status.textContent=text;output.replaceChildren();
    live.title='Insert PivotTable';freeze.title='Insert snapshot';
  }
  function perform(fn){
    message.textContent='';
    try{currentSource();fn()}catch(e){message.textContent=e.message}
  }
  function start(label){
    reset(label);controller=new AbortController();return controller.signal;
  }
  function failure(e){
    reset('Check the question or choose different fields.');
    message.textContent=e.message;
  }
  function columns(fill,names,blank=false){
    fill.replaceChildren();
    if(blank)fill.add(new Option('All rows',''));
    for(const name of names)fill.add(new Option(name,name));
  }
  function updateFields(){
    const date=types[data.frame.columns.indexOf(by.value)]==='Date';
    period.parentElement.hidden=!date;
    if(!date)period.value='exact';
    field.disabled=aggregate.value==='rows';
    order.disabled=kind.disabled=!by.value;
  }
  function use(question){
    if(!data)return;
    args=question;
    aggregate.value=args.aggregate;
    if(args.field)field.value=args.field;
    by.value=args.by||'';order.value=args.order;period.value=args.period;
    kind.value=by.value&&types[data.frame.columns.indexOf(by.value)]==='Date'&&order.value==='label'?'line':'bar';
    updateFields();
    calculate();
  }
  async function choose(){
    const rev=++sourceRevision,signal=start('Reading all visible rows in Blood…');
    data=null;args=null;options.hidden=true;ask.disabled=submit.disabled=true;
    ask.value='';prompts.replaceChildren();
    try{
      currentSource();
      const input=choices[+source.value].read();
      const sourceData=analysisSnapshot(input);
      const info=await transformInWorker({frame:sourceData.frame,ignore_case:true},signal,clock,'profile');
      if(rev!==sourceRevision||signal.aborted||!dialog.open)return;
      data=sourceData;profiles=info;types=profiles.map(profileType);
      columns(field,data.frame.columns);columns(by,data.frame.columns,true);
      options.hidden=false;ask.disabled=submit.disabled=false;
      const suggestions=analysisSuggestions(input,profiles);
      for(const {text,option} of suggestions){
        const chip=action(agentText(text,56),()=>{ask.value=text;use(option)},'outline');
        chip.title=text;prompts.append(chip);
      }
      const first=initial||suggestions[0];initial=null;ask.value=first.text;
      use(first.option);
    }catch(e){if(rev===sourceRevision&&!signal.aborted)failure(e)}
  }
  function askQuestion(){
    if(!data)return;
    try{
      const next=analysisParse(ask.value,data.frame,types);
      use(next);
    }catch(e){failure(e)}
  }
  function changeFields(e){
    if(!data)return;
    updateFields();
    args={aggregate:aggregate.value,...(field.disabled?{}:{field:field.value}),...(by.value?{by:by.value}:{}),
      period:period.value,order:order.value,limit:args?.limit||12,...(args?.where?{where:args.where}:{})};
    if(e.target===by){
      const date=types[data.frame.columns.indexOf(by.value)]==='Date';
      order.value=args.order=date?'label':'desc';kind.value=date?'line':'bar';
    }
    ask.value=analysisPrompt(args);calculate();
  }
  function insert(pivot){
    perform(()=>{
      if(!plan||!result)throw Error('Run the question again before inserting.');
      if(groupedSheets().length)throw Error('Ungroup worksheets to add an analysis sheet.');
      if(pivot)insertAnalysisPivot(data,plan,result,kind.value);
      else insertAnalysisSnapshot(data,plan,result,kind.value);
      dialog.close();
    });
  }
  function draw(){
    if(!result)return;
    const reason=analysisPivotReason(data,plan,result);
    live.title=reason||'Add a PivotTable and a linked chart';
    live.disabled=!!reason;
    recipe.disabled=data.input.range[2]-data.input.range[0]>=64;
    freeze.disabled=!result.items.length;
    freeze.className=live.disabled?'primary':'outline';
    freeze.title='Copy the displayed groups and link the chart to that copy.';
    status.textContent=reason||'Live PivotTable and chart · Refresh to update groups and order.';
    output.replaceChildren(analysisAnswer(data,plan,result,kind.value,inspect,offset=>{
      args={...args,offset};calculate();
    }));
    output.scrollTop=0;
  }
  function inspect(item){
    perform(()=>{
      const leave=()=>{draw();output.querySelector('.ad-bar')?.focus()};
      const jump=(x,y)=>perform(()=>{
        analysisEnsureCurrent(data);jumpAuditCell(auditId(data.input.i,x,y));dialog.close();
      });
      output.replaceChildren(analysisRecords(data,plan,item,leave,jump));
      output.scrollTop=0;output.querySelector('button')?.focus();
    });
  }
  async function calculate(){
    const signal=start('Calculating all groups in Blood…'),rev=task;
    try{
      currentSource();
      const request=analysisPlan(data.frame,args);
      const report=await transformInWorker(request,signal,clock,'analysis');
      if(rev!==task||signal.aborted||!dialog.open)return;
      currentSource();
      plan=request;result=report;draw();
    }catch(e){if(rev===task&&!signal.aborted)failure(e)}
  }
  form.onsubmit=e=>{e.preventDefault();askQuestion()};
  ask.oninput=()=>reset('Press Enter to calculate this question.');
  for(const control of [aggregate,field,by,period,order])control.onchange=changeFields;
  kind.onchange=draw;source.onchange=choose;
  dialog.addEventListener('close',()=>{controller?.abort();task++;sourceRevision++},{once:true});
  open(source);choose();
}
