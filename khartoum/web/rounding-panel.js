'use strict';
function roundingStart(scope){
  const [x,y,r,d]=rect(),table=tableAt(x,y);
  const result={range:activeAreas()?'':selectionAddress(),target:'',places:'2',basis:'both'};
  if(table&&table.header!==false&&x===r&&!activeAreas()){
    const [left,top,,bottom]=tableBody(table);
    if((y===d||y===top&&d===bottom)&&scope.visibleRange(auditId(book.index,left,top-1),auditId(book.index,table.range[2],top-1))){
      result.table=table.name;
      result.field=table.columns[x-left].name;
    }
  }
  return result;
}
function roundingPanel({session,scope,view,draft,run,mode,note,subtitle,jump,bottom,message,one,showReview}){
  const state=draft.rounding??=roundingStart(scope);
  const tables=scope.tabs().flatMap(i=>(book.sheets[i].tables||[]).filter(t=>{
    const [x,y,r]=t.range;
    return t.header!==false&&scope.visibleRange(auditId(i,x,y),auditId(i,r,y));
  }).map(t=>[t.name,t.name+' · '+book.sheets[i].name]));
  const data=selectInput('Source',[['','Cell range'],...tables],state.table||'');
  const column=selectInput('Amount field',[]),range=textInput('Amount range',state.range);
  range.placeholder='D2:D12';
  const target=textInput('Recorded total',state.target);target.placeholder='Optional cell';
  const places=selectInput('Decimal places',seq(7).map(n=>[String(n),String(n)]),state.places);
  const basis=selectInput('Required match',[['both','Both methods'],['lines','Round each line'],['once','Round once']],state.basis);
  const inputs=element('div','rn-fields'),results=element('div','rn-results');
  const area=agentField('Amount range',range),field=agentField('Amount field',column);
  const title=group(subtitle('Check rounding'),element('div','grow'),element('small','aw-hint','Original values stay unchanged'));
  const button=run('Compare totals',()=>calculate(),'primary','Play');
  inputs.append(agentField('Source',data),area,field,agentField('Decimal places',places),
    agentField('Recorded total',target),agentField('Required match',basis),button);
  view.append(title,inputs,results);
  function fields(){
    area.hidden=!!data.value;field.hidden=!data.value;
    column.replaceChildren();
    if(data.value){
      for(const c of tableByName(data.value).table.columns)column.add(new Option(c.name,c.name));
      if([...column.options].some(o=>o.value===state.field))column.value=state.field;
    }
  }
  function clear(){
    basis.disabled=!target.value.trim();
    if(basis.disabled)basis.value='both';
    Object.assign(state,{range:range.value,table:data.value,field:column.value,places:places.value,
      target:target.value,basis:basis.value});
    message.textContent='';
    results.replaceChildren(note(data.value?'Compare the table’s data rows. The heading and totals row are excluded.':
      'Enter one column of amounts without the heading or total. Give an optional recorded total in another cell.'));
    bottom('Every amount is checked, including values hidden by formatting.',action('Recipes',()=>mode('recipes'),'outline','ListRestart'));
  }
  function calculate(offset=0){
    const source=data.value?{table:data.value,field:column.value}:{range:one(range.value)};
    const args={...source,places:Number(places.value),...(target.value.trim()?{target:one(target.value),basis:basis.value}:{})};
    const result=session.call('check_rounding',{...args,showAmounts:true,limit:6,offset});
    const {numbers,blanks,changed,amounts,matches,hidden,hiddenTarget}=result;
    const job={format:session.recipes.format,steps:[{tool:'check_rounding',args}]};
    results.replaceChildren();
    const status=element('div','rn-heading');
    status.setAttribute('role','status');
    status.append(element('h4','',roundingHeadline(result)),element('span',result.ok?'aw-ready':'rn-review',result.ok?'Passed':'Review'));
    results.append(status);
    if(amounts){
      const list=element('div','rn-amounts');
      function amount(title,key,detail){
        const node=element('div'),match=key!=='target'&&args.target&&(matches===key||matches==='both');
        if(match)node.classList.add('rn-match');
        node.append(element('span','',title),element('strong','',roundingLabel(amounts[key],args.places)),
          element('span','',match?'Matches recorded total':detail));
        list.append(node);
      }
      amount('Round each line','lines','Round, then add');
      amount('Round once','once','Add, then round');
      if(args.target)amount('Recorded total','target',result.target+(result.targetChanged?' · rounded':''));
      results.append(list);
      if(result.drift)results.append(note(roundingPrecision(result)));
      if(matches==='neither')results.append(note('Neither method explains the recorded total. Check the amounts, the range and the number of decimal places.'));
      if(hidden||hiddenTarget)results.append(note('Formatting hides '+(hidden+Number(!!hiddenTarget))+' of the values used here. Check the marked cells before relying on these totals.'));
    }else results.append(note(roundingExplanation(result)));
    const findings=element('div','rn-findings');
    const stats=auditNumber(numbers)+' amounts · '+auditNumber(changed)+' change when rounded'+(blanks?' · '+auditNumber(blanks)+' blanks skipped':'');
    findings.append(element('span','',stats));
    if(result.total>6){
      const previous=run('Previous',()=>calculate(offset-6),'outline','ChevronLeft');
      previous.disabled=offset===0;
      const next=run('Next',()=>calculate(result.next),'outline','ChevronRight');
      next.disabled=result.next==null;
      findings.append(group(previous,element('span','',(offset+1)+'–'+(offset+result.items.length)+' of '+auditNumber(result.total)),next));
    }
    results.append(findings);
    if(result.items.length){
      const rows=result.items.map(({address,kind})=>{
        let raw='—',rounded='—';
        if(['hidden','rounded','hidden_rounded','hidden_target'].includes(kind)){
          const amount=agentValue(scope.point(address)).value;
          raw=String(Number(amount.toPrecision(15)));
          // Request the same precision from Blood. JS toFixed differs at
          // decimal ties, including the three fees in the Penny example.
          const one=session.call('check_rounding',{range:address,places:args.places,showAmounts:true});
          rounded=roundingLabel(one.amounts.once,args.places);
        }
        return [jump(address),raw,rounded,roundingReasons[kind]];
      });
      results.append(agentResultTable('Amounts to inspect',['Cell','Stored value','Rounded','Finding'],rows));
    }
    const add=run('Add to recipe',()=>{
      draft.steps=agentDraftSteps(session,{format:job.format,steps:[...(draft.steps||[]),...job.steps]});
      draft.result=null;mode('recipes');
    },'outline','ListRestart');
    const save=run('Save check',()=>download('Rounding.khrecipe.json',JSON.stringify(job,null,2)+'\n','application/json'),'outline','FileDown');
    const actions=[add,save];
    if(args.table&&amounts&&!hidden&&!hiddenTarget&&!result.drift){
      const {table:t}=tableByName(args.table);
      const names=new Set(t.columns.map(c=>c.name.toUpperCase()));
      let name='Billed',index=2;
      while(names.has(name.toUpperCase()))name='Billed '+index++;
      const preview=run('Preview rounded column',()=>{
        const {i,x,top}=roundingSource(scope,args),style=sheetCellStyle(book.sheets[i],x,top);
        const usd=style.format==='currency'&&!style.numFmt||/"\$"/.test(style.numFmt||'');
        const request={table:args.table,left:args.field,operation:'round',digits:args.places,name,format:usd?'currency':'number',
          ...(t.totals?{total:'sum'}:{})};
        const r=agentSession({tools:['preview_column'],formulas:true}).call('preview_column',request);
        const check={table:args.table,field:name,places:args.places,...(args.target?{target:args.target}:{})};
        const steps=[{tool:'check_rounding',args:check}];
        if(t.totals){
          const total=agentAddress(i,t.range[2]+1,t.range[3]);
          steps.push({tool:'check_rounding',args:{table:args.table,field:args.field,places:args.places,target:total,basis:'lines'}});
        }
        showReview(r.proposal,{format:job.format,steps});
      },'primary','SquareFunction');
      actions.push(preview);
      bottom('Preview “'+name+'” beside the original amounts.'+(args.target?' Check its sum against '+result.target+'.':''),...actions);
    }else bottom('Saved checks contain the rules and addresses. Amounts stay in the sheet.',...actions);
  }
  data.onchange=()=>{fields();clear()};
  for(const el of [column,basis,places])el.onchange=clear;
  for(const el of [range,target])el.oninput=clear;
  inputs.onkeydown=e=>{if(e.key==='Enter'&&e.target.matches('input')){e.preventDefault();button.click()}};
  fields();clear();
  if(data.value||(!activeAreas()&&a.x===b.x&&a.y!==b.y))calculate();
}
