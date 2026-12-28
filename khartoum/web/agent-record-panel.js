'use strict';
function agentRecordLabel({table,keys}){
  return table+' · '+keys.map(k=>k.field+' = '+JSON.stringify(k.equals)).join(' + ');
}
function agentRecordDefaultKey(columns){
  return columns.find(v=>/^(?:id|key|receipt|sku|ref(?:erence)?|invoice|ticket|folio|código|clave|recibo)$/i.test(v))||
    columns.find(v=>/(?:\b|_)(?:id|code|number|no\.?|#|ref|folio|número)$/i.test(v))||columns[0];
}
function agentRecordCapture(table,keys,cells){
  agentRequire(cells.length&&cells.length<=24,'Choose one to 24 fields to check.');
  const checks=cells.map(({field,type,value,clipped})=>{
    agentRequire(!clipped,'Choose fields with at most 160 characters per value.');
    return {field,expected:value,...(type==='error'?{rule:'error'}:{})};
  });
  return {tool:'check_record',args:{table,keys,checks}};
}
function agentRecordPanel({session,scope,view,draft,run,mode,note,subtitle,jump,bottom,message,showReview}){
  const candidates=scope.tabs().flatMap(i=>(book.sheets[i].tables||[]).filter(t=>{
    const [l,top,r]=t.range;
    return scope.visibleRange(auditId(i,l,top),auditId(i,r,top));
  }).map(t=>({t,i})));
  const back=action('Back to inspect',()=>mode('inspect'),'outline','ArrowLeft');
  bottom('Record checks keep the key when the table is sorted.',back);
  if(!candidates.length){
    view.append(note('Select a list with headings and choose Data → Create table first.'));return;
  }
  const previous=draft.record;
  const table=selectInput('Record table',candidates.map(({i,t})=>[t.name,t.name+' · '+book.sheets[i].name]),
    previous?.table||candidates.find(c=>c.t===tableAt())?.t.name||candidates[0].t.name);
  const controls=element('div','aw-record-keys'),result=element('div','aw-record-result');
  const find=run('Look up',lookup,'primary','Search');
  const more=run('Add key',()=>{addKey();invalidate();inputs.at(-1).field.focus()},'outline','Plus');
  const inputs=[];
  let columns,selected;
  const tip='Use a unique key. A fixed ID is safer than a calculated amount.';
  const title=group(subtitle('Find a record'),element('div','grow'),agentField('Table',table));
  title.classList.add('aw-record-top');
  view.append(title,controls,group(more,element('div','grow'),find),result);
  function invalidate(){
    message.textContent='';result.replaceChildren();bottom(tip,back);
  }
  function defaults(field){
    const raw=selected[columns.indexOf(field)]||'';
    if(raw.startsWith('n'))return ['number',raw.slice(1)];
    if(raw.startsWith('b'))return ['logical',raw==='b1'?'TRUE':'FALSE'];
    if(raw.startsWith('d')&&Number.isInteger(+raw.slice(1)))return ['date',transformText(raw)];
    return ['text',raw.startsWith('s')&&raw.length<=161&&!/[\r\n]/.test(raw)?raw.slice(1):''];
  }
  function addKey(spec){
    const name=spec?.field||agentRecordDefaultKey(columns.filter(c=>!inputs.some(v=>v.field.value===c)));
    const field=selectInput('Key field',columns,name);
    const type=selectInput('Key type',[['text','Text'],['number','Number'],['date','Date'],['logical','TRUE / FALSE']]);
    const value=textInput('Exact key');value.maxLength=160;
    const item={field,type,value};
    const remove=action('Remove key',()=>{
      inputs.splice(inputs.indexOf(item),1);invalidate();draw();more.focus();
    },'outline','X');
    item.row=group(agentField('Key field',field),agentField('Type',type),agentField('Exact key',value),remove);
    item.row.classList.add('aw-record-key');item.remove=remove;
    function reset(){
      [type.value,value.value]=defaults(field.value);
      invalidate();
    }
    reset();
    if(spec){
      type.value=spec.type;value.value=spec.value;
    }
    field.onchange=reset;type.onchange=value.oninput=invalidate;
    value.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();find.click()}};
    inputs.push(item);draw();
  }
  function draw(){
    controls.replaceChildren(...inputs.map(v=>v.row));
    for(const item of inputs)item.remove.hidden=inputs.length<=1;
    more.hidden=inputs.length>=Math.min(4,columns.length);
  }
  function setup(saved){
    controls.replaceChildren();inputs.length=0;invalidate();find.disabled=more.disabled=true;
    try{
      const {input,rows,frame}=agentTableSource(scope,{table:table.value});
      columns=input.columns;
      const index=input.i===book.index?Math.max(0,rows.indexOf(a.y)):0;
      selected=frame.cells.slice(index*columns.length,(index+1)*columns.length);
      if(saved)for(const key of saved.keys)addKey(key);else addKey();
      find.disabled=more.disabled=false;
    }catch(error){message.textContent=error.message}
  }
  function keyValue(key){
    const text=key.value.value;
    if(key.type.value==='date')return {date:text};
    if(key.type.value==='number')return agentNumber(text);
    if(key.type.value==='logical'){
      agentRequire(/^(true|false)$/i.test(text.trim()),'Enter TRUE or FALSE for a logical value.');
      return text.trim().toUpperCase()==='TRUE';
    }
    return text;
  }
  function lookup(){
    invalidate();
    const keys=inputs.map(k=>({field:k.field.value,equals:keyValue(k)}));
    const spec={table:table.value,keys};
    const cells=[];
    // A wide table can require several bounded read_record calls.
    let info;
    for(let i=0;i<columns.length;i+=24){
      info=session.call('read_record',{...spec,fields:columns.slice(i,i+24)});
      cells.push(...info.cells);
    }
    draft.record={table:table.value,keys:inputs.map(k=>({field:k.field.value,type:k.type.value,value:k.value.value}))};
    const isKey=field=>keys.some(k=>k.field===field);
    const choices=cells.map((c,i)=>{
      const box=checkBox(c.field,!isKey(c.field)&&!c.clipped&&i<24);
      box.el.disabled=!!c.clipped;box.el.setAttribute('aria-label','Check '+c.field);
      return box;
    });
    const label=element('p','aw-verdict','One match · '+info.sheet+' · Row '+info.row);
    label.setAttribute('role','status');label.tabIndex=-1;
    const pick=()=>cells.filter((_,i)=>choices[i].el.checked);
    function append(step){
      const steps=[...(draft.steps||[]),step];
      agentDraftSteps(session,{format:session.recipes.format,steps});
      draft.steps=steps;draft.result=null;mode('recipes');
    }
    const pin=run('Add record check',()=>append(agentRecordCapture(spec.table,keys,pick())),'primary','ListChecks');
    const read=run('Add lookup',()=>{
      const fields=pick().map(v=>v.field);
      agentRequire(fields.length&&fields.length<=24,'Choose one to 24 fields.');
      append({tool:'read_record',args:{...spec,fields}});
    },'outline','Plus');
    const editable=cells.filter(c=>{
      if(isKey(c.field)||!['number','boolean'].includes(c.type))return false;
      try{agentInput(scope,c.address,c.value);return true}catch{return false}
    });
    const buttons=[];
    if(editable.length){
      const scenario=run('What if…',()=>{
        agentRecordScenario({spec,editable,cells,session,back:()=>{lookup();result.firstChild.focus()},bottom,result,subtitle,run,showReview,note});
      },'outline','ChartColumn');
      buttons.push(scenario);
    }
    result.append(label,note('Select fields to save. A check expects these values. A lookup returns the latest ones.'),
      agentResultTable('Matched record',['Field','Cell','Result','Type'],cells.map((c,i)=>
        [choices[i].row,jump(c.address),agentCellLabel(c),isKey(c.field)?'Key':c.formula?'Formula':c.type])));
    bottom('Saved steps contain keys and any expected values.',read,...buttons,pin);
    label.scrollIntoView({block:result.offsetHeight+label.offsetTop>view.clientHeight?'start':'nearest'});
  }
  table.onchange=()=>setup();setup(previous);
  if(previous&&inputs.length)lookup();
}
function agentRecordScenario({spec,editable,cells,session,back,bottom,result,subtitle,run,showReview,note}){
  const numbers=editable.filter(c=>c.type==='number');
  const outputs=cells.filter(c=>c.formula&&c.type==='number');
  const modes=[['set','Change a value']];
  if(outputs.length&&numbers.length)modes.push(['seek','Goal Seek']);
  const operation=selectInput('Scenario',modes),input=selectInput('Change field',[]);
  const output=selectInput('Watch field',[]),value=textInput('New value or goal');
  const fields=element('div','aw-column-fields');
  const explain=note(''),valueLabel=agentField('New value',value);
  const seek=()=>operation.value==='seek';
  function options(select,items){
    select.replaceChildren(...items.map(c=>new Option(c.field,c.field)));
  }
  function hint(){
    const c=cells.find(c=>c.field===(seek()?output.value:input.value));
    valueLabel.firstChild.textContent=seek()?'Target result':c.type==='boolean'?'New value (TRUE or FALSE)':'New value';
    explain.textContent=c.field+' is currently '+agentDisplay(c)+' at '+c.address+'.';
    value.placeholder=String(c.value);value.value='';
  }
  function configure(){
    options(input,seek()?numbers:editable);
    options(output,seek()?outputs:[...outputs,...cells.filter(c=>!outputs.includes(c))]);hint();
  }
  const preview=run('Preview record',()=>{
    const args={...spec,input:input.value};
    const original=editable.find(c=>c.field===args.input);
    if(seek()){args.output=output.value;args.goal=agentNumber(value.value)}
    else{
      if(original.type==='boolean'){
        agentRequire(/^(?:true|false)$/i.test(value.value.trim()),'Use TRUE or FALSE.');
        args.value=value.value.trim().toLowerCase()==='true';
      }else args.value=agentNumber(value.value);
      args.watch=[output.value];
    }
    showReview(session.call('preview_record',args).proposal);
  },'primary','Search');
  operation.onchange=configure;input.onchange=()=>{if(!seek())hint()};output.onchange=()=>{if(seek())hint()};configure();
  fields.append(agentField('Scenario',operation),agentField('Change field',input),agentField('Watch field',output),valueLabel);
  result.replaceChildren(subtitle('What if · '+agentRecordLabel(spec)),fields,explain);
  bottom('Recalculate a copy, then review.',action('Back to record',back,'outline','ArrowLeft'),preview);
  operation.focus();
}
