'use strict';
const agentColumnOperations=[
  ['product','Multiply','Multiply the two values.'],
  ['sum','Add','Add the two values.'],
  ['difference','Subtract','Subtract the second value from the first.'],
  ['ratio','Divide','Divide the first value by the second.'],
  ['percent_change','Percentage change','Enter the new value first and the original value second.'],
  ['margin','Profit margin','Subtract the cost from revenue, then divide by revenue.'],
  ['increase_by','Increase by a rate','Add a rate to the first value. Enter 20% or 0.2 for a 20% increase.'],
  ['decrease_by','Decrease by a rate','Deduct a rate from the first value. Enter 20% or 0.2 for a 20% deduction.'],
  ['round','Round one field','Keep the original amounts and round each row in a new column.'],
  ['days_between','Days between','Subtract the start date from the end date. Times can produce partial days.']
];
function agentColumnPanel({view,scope,draft,run,mode,note,subtitle,bottom,message,showReview}){
  const candidates=scope.tabs().flatMap(i=>(book.sheets[i].tables||[]).filter(t=>{
    const [l,top,r]=t.range;
    return t.header!==false&&scope.visibleRange(auditId(i,l,top),auditId(i,r,top));
  }).map(t=>({t,i})));
  const back=action('Back to inspect',()=>mode('inspect'),'outline','ArrowLeft');
  const header=group(subtitle('Add a calculated column'),element('div','grow'));
  view.append(header);
  if(!candidates.length){
    view.append(note('Select a headed range in the worksheet and choose Data → Create table first.'));
    bottom('This calculation needs an Excel table.',back);return;
  }
  const previous=draft.column||{};
  const table=selectInput('Source table',candidates.map(({i,t})=>[t.name,t.name+' · '+book.sheets[i].name]),
    previous.table||candidates.find(c=>c.t===tableAt())?.t.name||candidates[0].t.name);
  const heading=textInput('New heading',previous.name||'');heading.maxLength=255;
  const operation=selectInput('Operation',agentColumnOperations,previous.operation||'product');
  const first=selectInput('First field',[]),second=selectInput('Second field',[]);
  const amount=textInput('Number or rate',previous.amount??'');amount.placeholder='e.g. 20%';
  const decimals=selectInput('Round to',[['','No rounding'],...seq(13).map(k=>[k,k+' decimal '+(k===1?'place':'places')])],previous.digits??'');
  const display=selectInput('Number format',[['','Automatic'],['general','General'],['number','Number'],
    ['currency','Currency ($)'],['percent','Percentage']],previous.format||'');
  const total=selectInput('Totals row',[['','None'],['sum','Sum'],['average','Average']],previous.total||'');
  const fields=element('div','aw-column-fields');
  const otherCell=agentField('Second field',second);
  const amountCell=agentField('Number or rate',amount),totalCell=agentField('Totals row',total);
  const sourceInfo=element('small','aw-hint'),meaning=note('');
  const formula=element('code','aw-column-formula');
  formula.setAttribute('aria-label','Generated formula');
  const output=element('div','aw-column-example');
  const rate=()=>['increase_by','decrease_by'].includes(operation.value);
  function args(){
    const name=heading.value.trim();
    agentRequire(name,'Enter a heading for the new column.');
    const data={table:table.value,name,operation:operation.value,left:first.value};
    if(data.operation!=='round'){
      if(second.value)data.right=second.value;else data.value=agentNumber(amount.value);
    }
    if(decimals.value!=='')data.digits=Number(decimals.value);
    if(display.value)data.format=display.value;
    if(total.value&&!total.disabled)data.total=total.value;
    return data;
  }
  function hint(){
    const selected=candidates[table.selectedIndex].t;
    const [,top,,bottom]=tableBody(selected);
    const count=Math.max(0,bottom-top+1);
    const fixed=operation.value==='days_between';
    second.options[0].disabled=fixed;
    if(fixed&&!second.value)second.selectedIndex=Math.min(2,second.options.length-1);
    const unary=operation.value==='round';
    otherCell.hidden=unary;
    amountCell.hidden=unary||!!second.value;
    decimals.options[0].disabled=unary;
    if(unary&&!decimals.value)decimals.value='2';
    meaning.textContent=agentColumnOperations[operation.selectedIndex][2];
    sourceInfo.textContent=auditNumber(count)+' rows · '+selectionAddress(selected.range);
    const prev={name:heading.value,table:table.value,left:first.value,right:second.value,amount:amount.value,
      operation:operation.value,digits:decimals.value,format:display.value,total:total.value};
    draft.column=prev;
    output.replaceChildren();message.textContent='';
    try{
      const data=args(),expression=agentColumnExpressions(data);
      formula.textContent=expression.formula;
      if(expression.subtotal)formula.textContent+='\n'+expression.subtotal;
      const value=element('small','aw-hint',data.format?'':'Display · '+(expression.percent?'Percentage':'General'));
      if(value.textContent)output.append(value);
    }catch{formula.textContent='Choose the inputs and a heading to see the formula.'}
  }
  function choose(saved){
    const {t,i}=candidates[table.selectedIndex];
    const [l,top]=tableBody(t),numeric=[];
    first.replaceChildren();second.replaceChildren(new Option('A number or rate…',''));
    t.columns.forEach(({name},j)=>{
      const x=l+j;
      if(scope.visible(i,x,top)&&transformCell(book,model,i,x,top)[0]==='n')numeric.push(name);
      first.add(new Option(name,name));second.add(new Option(name,name));
    });
    const selected=t===tableAt()?t.columns[a.x-l]?.name:null;
    first.value=saved?.left||(numeric.includes(selected)?selected:numeric[0])||first.options[0].value;
    second.value=saved?.right??(rate()?'':numeric.find(n=>n!==first.value)||second.options[2]?.value||'');
    total.disabled=totalCell.hidden=!t.totals;
    if(total.disabled)total.value='';
    hint();
  }
  fields.append(agentField('Source table',table),agentField('New heading',heading),
    agentField('Operation',operation),agentField('First field',first),
    otherCell,amountCell,agentField('Round to',decimals),
    agentField('Number format',display),totalCell);
  table.onchange=()=>choose();
  operation.onchange=()=>{
    if(rate()&&second.value)second.value='';
    hint();
  };
  for(const item of [first,second,display,decimals,total])item.onchange=hint;
  for(const item of [heading,amount])item.oninput=hint;
  header.append(sourceInfo);
  view.append(fields,meaning,formula,output);
  const preview=run('Preview column',()=>{
    const request=args();
    const result=agentSession({formulas:true,tools:['preview_column']}).call('preview_column',request);
    showReview(result.proposal);
  },'primary','Play');
  bottom('The next column must be empty. Preview calculates on a copy.',back,preview);
  choose(previous);
  heading.focus();
}

function columnPreviewTable(request,rows){
  const unary=request.operation==='round';
  return agentResultTable('Calculated column preview',['Cell',request.left,...(unary?[]:[request.right||'Constant']),request.name],
    rows.map(({address,inputs,result})=>{
      const other=inputs[1]||{type:'number',value:request.value};
      const value=agentCellLabel(result);value.classList.add('aw-changed');
      const first=inputs[0];
      const original=unary&&first.type==='number'?{...first,display:String(Number(first.value.toPrecision(15)))}:first;
      return [address,agentCellLabel(original),...(unary?[]:[agentCellLabel(other)]),value];
    }));
}
function agentColumnReview({view,review,subtitle,note}){
  const {trial,plan}=review,{request,rows,blanks,errors}=trial;
  const info=group(subtitle(request.table+' · '+request.name),element('div','grow'),element('small','aw-hint',plan.destination));
  const formula=element('code','aw-column-formula',plan.formula+(plan.subtotal?'\n'+plan.subtotal:''));
  const description=note('The formula fills '+auditNumber(rows)+' rows and extends to new table rows. Display · '+plan.display+'.');
  view.append(info,formula,description);
  if(blanks)view.append(note(auditNumber(blanks)+' blank input values count as zero.'));
  const page=element('div','aw-column-page'),where=element('small','aw-hint'),size=10;
  where.setAttribute('role','status');
  let start=0,issue=-1;
  const prev=action('Previous',()=>draw(start-size),'outline','ArrowLeft');
  const next=action('Next',()=>draw(start+size),'outline','ArrowRight');
  const last=action('Last',()=>draw(Math.floor((rows-1)/size)*size),'outline');
  const first=action('First',()=>draw(0),'outline');
  const bar=group(where,element('div','grow'),first,prev,next,last);
  if(errors){
    const find=action('Next error',()=>{
      for(let j=0;j<rows;j++){
        issue=(issue+1)%rows;
        if(trial.test.getCell(trial.i,trial.top+issue+1,trial.x+1).type===16)break;
      }
      draw(Math.floor(issue/size)*size);
      page.querySelectorAll('tbody tr')[issue%size]?.scrollIntoView({block:'nearest'});
    },'outline');
    bar.insertBefore(find,first);
  }
  function draw(offset){
    start=offset;
    const samples=agentColumnRows(trial,start,size);
    page.replaceChildren(columnPreviewTable(request,samples));
    first.disabled=prev.disabled=start===0;next.disabled=last.disabled=start+samples.length>=rows;
    where.textContent=auditNumber(start+1)+'–'+auditNumber(start+samples.length)+' of '+auditNumber(rows)+' rows';
    if(issue>=start&&issue<start+size)page.querySelectorAll('tbody tr')[issue-start]?.classList.add('aw-column-error');
  }
  bar.classList.add('aw-column-pages');view.append(bar,page);draw(0);
  if(plan.subtotal){
    const result=withAgentWorkbook(trial.copy,trial.test,()=>agentValue({i:trial.i,x:trial.x,y:trial.bottom+1}));
    view.append(group(subtitle('Totals row'),agentCellLabel(result)));
  }
}
