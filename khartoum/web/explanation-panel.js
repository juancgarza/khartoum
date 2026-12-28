'use strict';
// Follow the selection until the reader jumps to an input. A pinned
// explanation stays beside that input, and edits refresh it in place.
let explanationPane=null;
function openExplanation(initial=auditId()){
  if(explanationPane)return explanationPane.show(initial);
  if(innerWidth<=1020){navigationPane?.detach();pivotFieldPane?.detach()}
  const owner=book._id,host=$('sheetBody'),pane=element('aside');
  pane.id='formulaExplanation';pane.setAttribute('aria-label','Formula explanation');
  const close=button('Close formula explanation','X',()=>detach(true));
  close.type='button';
  const title=group(element('h2','','Explain formula'),element('div','grow'),close);
  const follow=checkBox('Follow selection',true);
  const currentCell=action('Go to formula',()=>jumpAuditCell(anchor),'outline','ArrowUpRight');
  const controls=group(follow.row,element('div','grow'),currentCell);
  const content=element('div','ex-body'),actions=element('div','ex-actions');
  const result=element('div','ex-result');
  result.setAttribute('role','status');
  content.tabIndex=0;content.setAttribute('role','region');content.setAttribute('aria-label','Explanation and inputs');
  pane.append(title,controls,result,content,actions);
  let timer=0,anchor=initial,sheetAtOpen=book.sheets[Math.floor(initial/tabStride)];
  let previous,when,revision;
  function detach(redraw=false){
    window.removeEventListener('resize',reveal);
    clearTimeout(timer);pane.remove();host.classList.remove('explanation-open');explanationPane=null;
    if(redraw){layout();highlight();focusGrid()}
  }
  function pinInput(address){
    follow.el.checked=false;
    goTo(address);focusGrid();
  }
  function draw(){
    if(!pane.isConnected)return;
    if(book._id!==owner){detach();return}
    content.replaceChildren();actions.replaceChildren();result.replaceChildren();
    content.scrollTop=0;
    const {i,x,y}=auditPoint(anchor);
    currentCell.disabled=true;
    try{
      const scope=agentScope({formulas:true});
      const point=scope.at(i,x,y),value=agentValue(point);
      currentCell.disabled=false;
      const label=element('strong','',point.address);
      result.append(label,agentCellLabel(value));
      if(!auditSource(anchor)){
        content.append(element('p','ex-note','Select a cell containing a formula to see how Blood calculated it.'));
        return;
      }
      const info=explainFormula(scope,point.address);
      const formula=element('code','ex-formula',info.source);
      content.append(formula);
      if(info.sourceClipped)content.append(element('p','ex-note','The formula is abbreviated. Open the formula bar to read it in full.'));
      if(info.result.type==='error'&&errorsByValue[info.result.value])
        content.append(element('p','ex-fault',errorsByValue[info.result.value]));
      if(info.limited){
        content.append(element('p','ex-note',info.note));
        return;
      }
      if(info.inputs.length)showInputs(info.inputs);
      const body=element('ol','ex-steps');
      body.setAttribute('aria-label','Calculation steps');
      const labelRow=element('h3','','How it was calculated');
      content.append(labelRow,body);
      let shown=0;
      const more=action('Show more steps',appendSteps,'outline');
      function appendSteps(){
        const end=Math.min(info.steps.length,shown+24);
        while(shown<end){
          const item=info.steps[shown++];
          const elementRow=element('li','ex-step'+(item.kind==='decision'?' ex-decision':''));
          const row=element('div','ex-step-body');
          const kind=item.kind==='decision'?item.name+' branch':item.kind==='function'?item.name:
            item.kind==='read'?'Input':item.final?'Result':item.kind==='operator'?'Calculation':'Value';
          const step=element('small','',String(shown).padStart(2,'0')+'  ·  '+kind);
          row.append(step,element('p','',item.description));
          const expression=element('div','ex-expression');
          expression.append(element('code','',item.source));
          if(item.result!==undefined){
            expression.append(element('span','ex-equals','→'),element('code',item.error?'ex-fault':'ex-number',item.result));
          }
          row.append(expression);
          if(item.rows)row.append(element('small','',item.rows+' × '+item.columns+(item.sample?' · sample':'')));
          elementRow.append(row);body.append(elementRow);
        }
        more.hidden=shown===info.steps.length;
      }
      appendSteps();content.append(more);
      const evaluate=action('Evaluate step by step',()=>evaluationPanel(anchor),'outline','Play');
      actions.append(evaluate);
    }catch(error){
      result.replaceChildren();
      content.replaceChildren(element('p','ex-note',error instanceof WorkbookToolError?error.message:'Select an accessible formula to inspect its steps.'));
    }
  }
  function showInputs(inputs){
    const header=group(element('h3','','Inputs read'),element('span','ex-count',auditNumber(inputs.length)));
    const rows=element('div','ex-inputs');
    content.append(header,rows);
    let shown=0;
    const more=action('Show more inputs',append,'outline');
    function append(){
      const end=Math.min(inputs.length,shown+8);
      for(;shown<end;shown++){
        const input=inputs[shown],cell=action(input.address,()=>pinInput(input.address),'ex-reference');
        const line=element('div','ex-input');
        const caption=element('div','ex-cell');
        caption.append(cell);
        if(input.field)caption.append(element('small','',input.field));
        const value=input.result?agentCellLabel(input.result):element('small','',auditNumber(input.rows)+' × '+auditNumber(input.columns));
        line.append(caption,value);rows.append(line);
      }
      more.hidden=shown===inputs.length;
    }
    append();content.append(more);
  }
  function sync(now=false){
    if(!pane.isConnected)return;
    if(book._id!==owner){detach();return}
    const target=follow.el.checked?auditId():anchor;
    if(current().chartSheet&&follow.el.checked){detach();return}
    const s=book.sheets[Math.floor(target/tabStride)];
    if(!follow.el.checked&&s!==sheetAtOpen&&s?.name!==sheetAtOpen?.name)follow.el.checked=true;
    const next=follow.el.checked?auditId():target;
    if(!now&&anchor===next&&previous===model&&when===model.lastCalculation&&revision===storageState.latest)return;
    anchor=next;previous=model;when=model.lastCalculation;revision=storageState.latest;
    sheetAtOpen=book.sheets[Math.floor(anchor/tabStride)];
    clearTimeout(timer);
    if(now)draw();
    else{
      currentCell.disabled=true;actions.replaceChildren();result.replaceChildren();content.replaceChildren();
      timer=setTimeout(draw,85);
    }
  }
  function show(id){
    anchor=id;follow.el.checked=anchor===auditId();
    sheetAtOpen=book.sheets[Math.floor(id/tabStride)];
    sync(true);close.focus({preventScroll:true});
  }
  follow.el.onchange=()=>sync(true);
  pane.addEventListener('keydown',event=>{
    if(event.key==='Escape'){event.stopPropagation();event.preventDefault();detach(true)}
  });
  explanationPane={sync,show,detach};
  host.append(pane);host.classList.add('explanation-open');$('toast').hidden=true;
  function reveal(){
    if(pane.isConnected&&!current().chartSheet)revealCell(a.x,a.y);
  }
  window.addEventListener('resize',reveal);
  show(initial);layout();reveal();highlight();
}
