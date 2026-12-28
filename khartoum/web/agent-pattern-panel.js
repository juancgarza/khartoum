'use strict';
const formulaIssueNames={missing:'Empty cell',constant:'Constant',inconsistent:'Different formula'};
function agentFormulaChange(edit,before,after){
  const list=element('div','aw-formula-change');
  const old=element('code','aw-old',edit.from||'Blank');
  const next=element('code','aw-new',edit.to);
  const numbers=element('div','aw-movement');
  numbers.append(agentCellLabel(before),element('span','','→'),agentCellLabel(after));
  if(before.type===after.type&&before.value===after.value)numbers.append(element('small','','Same result'));
  list.append(old,next,numbers);
  return list;
}
function evidenceLabel(pairs){
  return pairs.map(pair=>pair.map(addr=>addr.slice(addr.lastIndexOf('!')+1)).join(' and ')).join(' / ');
}
function agentPatternPanel({session,scope,view,draft,run,mode,note,subtitle,jump,bottom,message,addresses,one,showReview}){
  const access=agentSession({formulas:true,tools:['audit_formulas','preview_repairs']});
  const state=draft.patterns??=(()=>{
    const table=tableAt();
    const single=a.x===b.x&&a.y===b.y;
    let area=single?table?tableBody(table):regionAround():rect();
    if(single&&!table&&!model.getCell(book.index,a.y+1,a.x+1)){
      const {x,y}=usedBounds();
      if((x+1)*(y+1)<=50000)area=[0,0,x,y];
    }
    const watch=Object.keys(current().watches||{}).filter(addr=>scope.visible(book.index,...position(addr)))
      .slice(0,8).map(addr=>quoteSheet(current().name)+'!'+addr).join(', ');
    return {range:quoteSheet(current().name)+'!'+selectionAddress(area),axis:'both',watch,offset:0,chosen:new Set()};
  })();
  const range=textInput('Scan range',state.range),watch=textInput('Watch results',state.watch);
  const axis=selectInput('Check direction',[['both','Both directions'],['down','Down columns'],['across','Across rows']],state.axis);
  watch.placeholder='Optional, e.g. E25, F25';
  range.spellcheck=watch.spellcheck=false;
  const fields=element('div','aw-fields aw-scan-fields');
  fields.append(agentField('Range',range),agentField('Direction',axis),agentField('Watch results',watch));
  const report=element('div','aw-scan'),status=element('small','aw-hint');
  status.setAttribute('role','status');
  const review=run('Review selected',()=>{
    const result=access.call('preview_repairs',{...state.request,addresses:[...state.chosen],
      ...(watch.value.trim()?{watch:addresses(watch.value)}:{})});
    showReview(result.proposal);
  },'primary','ListChecks');
  const scan=run('Check range',()=>check(0),'outline','Search');
  const add=run('Add to recipe',()=>{
    const step={tool:'audit_formulas',args:state.request};
    draft.steps=agentDraftSteps(session,{format:session.recipes.format,steps:[...(draft.steps||[]),step]});
    draft.result=null;mode('recipes');
  },'outline','ListRestart');
  function update(){
    review.disabled=!state.chosen.size;
    status.textContent=state.chosen.size+' of 12 selected';
  }
  function clear(){
    state.range=range.value;state.axis=axis.value;state.chosen.clear();state.offset=0;
    delete state.request;add.disabled=true;message.textContent='';
    report.replaceChildren(note('Check a block of up to 50,000 cells. Include the matching formulas on either side.'));update();
  }
  range.oninput=clear;watch.oninput=()=>{state.watch=watch.value};
  range.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();scan.click()}};
  axis.onchange=()=>{clear();scan.click()};
  function check(offset){
    const request={range:one(range.value),axis:axis.value};
    const data=access.call('audit_formulas',{...request,offset,limit:12});
    state.request=request;state.offset=offset;
    const counters=element('div','aw-counts');
    const {counts}=data;
    for(const [name,value] of [['Formulas',data.formulas],['Empty cells',counts.missing],
         ['Constants',counts.constant],['Different formulas',counts.inconsistent]]){
      const box=element('div');
      box.append(element('span','',name),element('b','',auditNumber(value)));
      counters.append(box);
    }
    report.replaceChildren(counters);
    const summary=data.total?data.total+' possible '+(data.total===1?'exception':'exceptions'):
      data.ok?'No breaks found':'No matching pattern';
    const title=subtitle(summary);
    const skipped=data.skipped?' · '+auditNumber(data.skipped)+' skipped':'';
    const info=element('small','aw-hint',auditNumber(data.examined)+' cells checked'+skipped);
    report.append(group(title,element('div','grow'),info));
    if(data.items.length){
      const table=agentResultTable('Formula exceptions',['Review','Cell','Current','Suggested formula'],data.items.map(item=>{
        const {address,kind,suggested}=item;
        const choice=element('input');choice.type='checkbox';choice.disabled=!suggested;
        choice.setAttribute('aria-label','Select '+address);choice.checked=state.chosen.has(address);
        choice.onchange=()=>{
          message.textContent='';
          if(choice.checked&&state.chosen.size>=12){
            choice.checked=false;message.textContent='Review up to 12 repairs at a time.';return;
          }
          if(choice.checked)state.chosen.add(address);else state.chosen.delete(address);
          update();
        };
        const cell=element('div','aw-scan-cell');
        cell.append(jump(address),element('small','',formulaIssueNames[kind]));
        const current=element('code','aw-source',item.source||agentDisplay(agentValue(scope.point(address))));
        const evidence=element('div','aw-candidate');
        evidence.append(suggested?element('code','aw-new',suggested):element('span','aw-explain',item.reason),
          element('small','','From '+evidenceLabel(item.pairs)));
        return [choice,cell,current,evidence];
      }));
      report.append(table);
      if(offset||data.next!=null){
        const prev=run('Previous',()=>check(Math.max(0,offset-12)),'outline','ArrowLeft');
        const next=run('Next',()=>check(data.next),'outline','ArrowRight');
        prev.disabled=!offset;next.disabled=data.next==null;
        report.append(group(element('small','aw-hint',(offset+1)+'–'+(offset+data.items.length)+' of '+data.total),
          element('div','grow'),prev,next));
      }
    }
    report.append(note(data.note));add.disabled=false;update();
  }
  const tools=group(subtitle('Check formula patterns'),element('div','grow'),add);
  view.append(tools,fields,report);
  bottom('Select the exceptions you want to preview. The workbook stays unchanged until you apply them.',status,scan,review);
  add.disabled=true;update();
  // Opening this tab is an explicit request to inspect the current block.
  // Errors keep the range editor available for a smaller selection.
  try{check(state.offset)}catch(error){message.textContent=error.message}
}
