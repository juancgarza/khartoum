"use strict";
function changeMeasureName(data,tables,previous,next){
  if(previous===next)return;
  if(!validColumnName(next)||data.measures.some(m=>m.name!==previous&&m.name.toUpperCase()===next.toUpperCase()))
    throw Error('Give each measure a unique name.');
  changeMeasureReferences(data,tables,(r,edit)=>{
    if(r.measure===previous)edit(r.node.field,measureColumnToken(next));
  });
}
function measureEditor(data,tables,index,save){
  const prior=data.measures[index],name=textInput('Formula measure name',prior?.name||'');
  const formula=textInput('Measure formula','='+(prior?.formula||''),'textarea');
  name.maxLength=255;formula.maxLength=4097;formula.spellcheck=false;
  const options=pivotFormats.slice();
  if(prior?.format&&!options.some(([v])=>v===prior.format))options.push([prior.format,prior.format]);
  const format=selectInput('Measure format',options,prior?.format||'');
  const order=checkBox('Rank the report by this measure',index===0);
  const list=selectInput('Insert in measure',[]),preview=element('div','pivot-result');
  const fact=tables.find(t=>t.name===data.table),qualified=measureTableToken(fact.name);
  const add=(label,rows)=>{
    if(!rows.length)return;
    const group=element('optgroup');group.label=label;
    for(const [title,value] of rows)group.append(new Option(title,value));
    list.append(group);
  };
  const base=fact.columns.map(c=>[c.name,qualified+measureColumnToken(c.name)]);
  add('Measures',data.measures.filter(m=>m!==prior).map(m=>[m.name,measureColumnToken(m.name)]));
  add('Sum of a column',base.map(([name,v])=>[name,'SUM('+v+')']));
  add('Row expressions',base);
  for(const l of data.links){
    const source=tables.find(t=>t.name===l.table);
    add('Related · '+l.table,source.columns.map(c=>[c.name,'RELATED('+measureTableToken(l.table)+measureColumnToken(c.name)+')']));
  }
  list.size=7;
  const templates=selectInput('Insert a function',[['','Insert function…'],...[
    'DIVIDE(, )','SUMX('+qualified+', )','AVERAGEX('+qualified+', )','COUNTROWS('+qualified+')',
    'DISTINCTCOUNT()','CALCULATE(, )','HASONEVALUE()','ISFILTERED()','HASONEFILTER()','ISCROSSFILTERED()',
    'SELECTEDVALUE()','FORMAT(, "#,##0.00")','SUM()','AVERAGE()','MIN()','MAX()','IF(, , )','ROUND(, 2)','COALESCE(, 0)','ABS()','BLANK()'
  ].map(v=>[v,v.slice(0,v.indexOf('('))])]);
  const p=panel(prior?'Edit measure':'Formula measure',prior?'Save':'Add',()=>{
    const {next,metric}=draft();
    save(next,metric);
  });
  p.dialog.classList.add('model-expression');
  function draft(){
    const metric={name:name.value.trim(),op:'FORMULA',column:'',formula:formula.value.trim().replace(/^=/,'').trim()};
    if(format.value)metric.format=format.value;
    if(prior?.language)metric.language=prior.language;
    if(!metric.name)throw Error('Give this measure a name.');
    const next=structuredClone(data);
    if(prior){
      changeMeasureName(next,tables,prior.name,metric.name);
      next.measures.splice(index,1);
    }
    const at=order.el.checked?0:index>0?index:prior&&next.measures.length?1:next.measures.length;
    next.measures.splice(at,0,metric);
    checkModel({...book,dataModel:next});
    return {next,metric};
  }
  function check(){
    clearTimeout(timer);
    if(!p.dialog.open)return;
    preview.replaceChildren();p.message.textContent='';
    try{
      const {next,metric}=draft();
      const test=previewModel(),i=model.tabs.length;
      test.dataModel=next;
      test.setUserInput(i,1,1,'=CUBEVALUE('+modelConnection+','+excelString('[Measures].'+mdxQuote(metric.name))+')');
      test.evaluate();
      const cell=test.getCell(i,1,1),value=cell?.text||'';
      const amount=cell?.type===1?renderedValue(value,+value,{numFmt:metric.format}):value;
      preview.append(element('small','','Grand total'),element('b',cell?.type===16?'fault':'',amount||'(blank)'));
    }catch(e){p.message.textContent=e.message}
  }
  let timer;
  function changed(){
    clearTimeout(timer);p.message.textContent='';preview.replaceChildren();
    if(name.value.trim()&&formula.value.trim()!=='='&&fact.range[3]-fact.range[1]<20000)timer=setTimeout(check,250);
  }
  function insert(text,offset=0){
    formula.focus();formula.setRangeText(text,formula.selectionStart,formula.selectionEnd,'end');
    if(offset)formula.selectionStart=formula.selectionEnd=formula.selectionEnd-offset;
    changed();
  }
  templates.onchange=()=>{
    const v=templates.value;
    if(!v)return;
    const pos=v.includes(qualified+', ')?v.indexOf(', ')+2:/^(?:COUNTROWS|BLANK)/.test(v)?v.length:v.indexOf('(')+1;
    templates.value='';insert(v,v.length-pos);
  };
  list.ondblclick=()=>insert(list.value);
  list.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();insert(list.value)}};
  const write=element('div','model-write');
  write.append(labelled('Formula',[formula]),templates,group(action('Check formula',check,'outline'),preview));
  const cols=element('div','model-editor-pair');
  cols.append(labelled('Fields and measures',[list,action('Insert',()=>insert(list.value),'outline')]),write);
  p.content.append(group(labelled('Name',[name]),labelled('Number format',[format])),
    element('small','','Use [Measure] for totals, SUMX for each row and RELATED for a lookup. CALCULATE changes the filters for one calculation.'),
    cols,order.row,element('small','','Supported DAX expressions run locally in Blood. The report includes equivalent worksheet formulas for Microsoft 365.'));
  p.content.oninput=changed;
  p.dialog.addEventListener('close',()=>clearTimeout(timer));
  p.open(prior?formula:name);
  if(prior)check();
}
