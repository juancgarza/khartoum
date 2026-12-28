"use strict";
function whatIfPanel(){
  const p=panel('What-if analysis','');
  const entry=whatIfAt(a.x,a.y,true);
  for(const [name,description,icon,fn] of [
    ['Goal Seek','Find the input that makes a formula reach your target.','SlidersHorizontal',goalSeekPanel],
    [entry?'Edit data table':'Data table',entry?'Adjust the inputs for '+selectionAddress(entry.range)+' or keep its results as values.':
      'Try one or two inputs across a range of possible values.','Table',dataTablePanel],
    ['Solver','Optimize a formula subject to resource limits and whole-number choices.','Binary',solverPanel],
    ['Scenario Manager','Save a set of inputs and compare the results side by side.','ListTree',scenarioManager],
    ['Loan planner','Compare extra payments and build a payoff schedule with equipment depreciation.','DollarSign',loanPlanner]
  ]){
    const b=action(name,()=>{p.dialog.close();fn()},'trial-choice',icon);
    b.append(element('small','',description));
    p.content.append(b);
  }
  p.open(p.content.firstChild);
}
function trialGrid(rows){
  const box=element('div','trial-grid'),table=element('table');
  for(const [i,row] of rows.entries()){
    const tr=element('tr');
    for(const [j,value] of row.entries()){
      const td=element(i&&j?'td':'th','',value??'');
      td.title=td.textContent;tr.append(td);
    }
    table.append(tr);
  }
  box.append(table);return box;
}
function suggestedInput(x,y){
  const visited=new Set(),queue=[[x,y]],choices=new Set();
  for(const [cx,cy] of queue){
    const key=ref(cx,cy);
    if(visited.has(key))continue;
    visited.add(key);
    const source=model.getCellContent(book.index,cy+1,cx+1);
    if(source.startsWith('=')){
      for(const {token:{Reference:v}} of tokensOf(source)){
        if(v&&(!v.sheet||v.sheet===current().name)&&queue.length<64)queue.push([v.column-1,v.row-1]);
      }
    }else if((source===''||numberAt(cx,cy)!==null)&&model.getCellArrayStructure(book.index,cy+1,cx+1)==='SingleCell')choices.add(key);
  }
  return choices.size===1?[...choices][0]:'';
}
function goalSeekPanel(){
  const output=textInput('Set cell',ref(a.x,a.y)),target=textInput('To value'),input=textInput('By changing cell',suggestedInput(a.x,a.y));
  target.placeholder='Number or %';input.placeholder='B3';
  const preview=element('div','trial-preview');
  preview.setAttribute('aria-live','polite');
  let draft=null;
  const p=panel('Goal Seek','Solve',()=>{
    if(!draft){
      const result=seekInput(output.value,target.value,input.value);
      const {i,input:cell,output:out,trial,point,actual}=result;
      const detail=(address,index)=>[address,trialText(model,address,index)||'Blank',trialText(trial,address,index)];
      const table=trialGrid([['Cell','Current','Proposed'],detail(cell,book.index),detail(out,i)]);
      preview.replaceChildren(table,element('small','',cell+' = '+point+'   ·   '+out+' = '+actual));
      draft=result;
      p.ok.textContent='Apply result';p.ok.focus();return false;
    }
    // The workbook could have changed via a linked source while this dialog
    // was open. Do not silently apply a different solution.
    const next=seekInput(output.value,target.value,input.value);
    if(draft.value!==next.value||draft.input!==next.input||draft.output!==next.output){
      reset();throw Error('The inputs changed. Solve again to review the new result.');
    }
    writeCells(()=>set(...position(next.input),next.value));
    notice(next.input+' set to '+trialText(model,next.input)+' · '+next.output+' is '+trialText(model,next.output,next.i));
  });
  const reset=()=>{draft=null;p.ok.textContent='Solve';preview.replaceChildren();p.message.textContent=''};
  p.content.append(element('p','','Choose a formula, its target value and a single input on this sheet. Review the solution before applying it.'),
    group(labelled('Set cell',[output]),labelled('To value',[target])),labelled('By changing cell',[input]),preview);
  p.content.oninput=reset;
  p.open(inputText(raw(a.x,a.y)).startsWith('=')?target:output);
}
function trialView(entry,test){
  const [l,t,r,d]=entry.range;
  const count=(r-l)*(d-t),nw=Math.min(7,r-l),nh=Math.min(6,d-t);
  const grid=seq(nh+1).map(j=>seq(nw+1).map(k=>trialText(test,ref(l+k,t+j))));
  const info=count.toLocaleString('en-US')+' result'+(count===1?'':'s')+
    (count>nw*nh?' · Showing '+selectionAddress([l,t,l+nw,t+nh]):'');
  return [trialGrid(grid),element('small','',info)];
}
function dataTablePanel(){
  const entry=whatIfAt(a.x,a.y,true),initial=entry?.range||rect();
  const address=textInput('Table range',selectionAddress(initial)),row=textInput('Row input cell',entry?.row),
    column=textInput('Column input cell',entry?.column);
  const preview=element('div','trial-preview'),help=element('p');
  const field=(name,node)=>labelled(name,[node]);
  row.placeholder='Across →';column.placeholder='Down ↓';
  let timer;
  function read(){
    return {range:rangeOf(address.value),row:row.value.trim()?inputAddress(row.value):'',
      column:column.value.trim()?inputAddress(column.value):''};
  }
  const p=panel(entry?'Edit data table':'Data table',entry?'Update table':'Create table',()=>{
    saveDataTable(read(),entry);
  });
  function draw(){
    clearTimeout(timer);preview.replaceChildren();p.message.textContent='';
    help.textContent='Include both headers. Fill in one input cell or both.';
    try{
      const data=read(),[l,t,r,d]=data.range;
      if(l===r||t===d)throw Error('Include a header row, a header column and an empty results area.');
      if(!data.row&&!data.column)return;
      help.textContent=data.row&&data.column?
        'Use a formula in '+ref(l,t)+'. The top row replaces '+data.row+' and the first column replaces '+data.column+'.':
        data.row?'Put trial values across the top. Enter result formulas down '+selectionAddress([l,t+1,l,d])+'.':
          'Put trial values down the left. Enter result formulas across '+selectionAddress([l+1,t,r,t])+'.';
      const test=tableTrial(data,entry);
      preview.append(...trialView(data,test));
    }catch(e){p.message.textContent=e.message}
  }
  p.content.append(field('Table range including headers',address),group(field('Row input cell',row),field('Column input cell',column)),help,preview);
  p.content.oninput=()=>{clearTimeout(timer);timer=setTimeout(draw,225)};
  p.dialog.addEventListener('close',()=>clearTimeout(timer));
  if(entry){
    function remove(keep){removeDataTable(entry,keep);p.dialog.close()}
    p.content.append(group(action('Convert to values',()=>remove(true),'outline'),action('Clear results',()=>remove(false),'outline')));
  }
  draw();
  p.open(initial[0]===initial[2]||initial[1]===initial[3]?address:initial[2]-initial[0]>initial[3]-initial[1]?row:column);
}

function editScenario(prior,after){
  const fallback=prior||current().scenarios?.[current().scenarioIndex??0];
  const initial=fallback?fallback.inputs.map(c=>c.address).join(', '):selectionAddress();
  const name=textInput('Scenario name',prior?.name),addresses=textInput('Changing cells',initial);
  const comment=textInput('Comment',prior?.comment),fields=element('div','scenario-fields');
  const saved=new Map(prior?.inputs.map(c=>[c.address,c.value]));
  let editors=new Map(),last='';
  function read(){
    const cells=scenarioAddresses(addresses.value);
    for(const address of cells)changingCell(address);
    for(const [addr,input] of editors)saved.set(addr,input.value);
    if(last!==addresses.value||!editors.size){
      fields.replaceChildren();editors=new Map();last=addresses.value;
      for(const addr of cells){
        const cell=textInput('Value for '+addr,saved.get(addr)??raw(...position(addr)));
        editors.set(addr,cell);
        fields.append(labelled(addr,[cell]));
      }
    }
    return cells.map(address=>({address,value:editors.get(address).value}));
  }
  const p=panel(prior?'Edit scenario':'Add scenario','Save scenario',()=>{
    const inputs=read();
    const item={...prior,name:name.value.trim(),comment:comment.value.trim(),inputs};
    saveScenario(item,prior);after(item);
  });
  const refresh=()=>{
    p.message.textContent='';
    try{read()}catch(e){fields.replaceChildren();editors.clear();p.message.textContent=e.message}
  };
  addresses.oninput=refresh;
  const capture=action('Use current values',()=>{saved.clear();last='';editors.clear();refresh()},'outline');
  p.content.append(labelled('Scenario name',[name]),labelled('Changing cells',[addresses]),
    element('small','','Use a range or a list such as B2, B4:B6. Enter up to 32 values.'),fields,capture,labelled('Comment',[comment]));
  refresh();p.open(name);
}
function scenarioManager(){
  const s=current();
  const list=selectInput('Saved scenario',[]),results=textInput('Result cells',s.scenarioResults?.join(', ')||
    (inputText(raw(a.x,a.y)).startsWith('=')?ref(a.x,a.y):''));
  results.placeholder='Optional, e.g. B8, B10';
  const description=element('p'),preview=element('div','trial-preview');
  const active=()=>s.scenarios?.[+list.value];
  function targets(){return results.value.trim()?scenarioAddresses(results.value):[]}
  const p=panel('Scenario Manager','Show scenario',()=>{
    showScenario(active(),targets());notice('Showing '+active().name);
  });
  const openEditor=item=>editScenario(item,refresh);
  const add=action('Add',()=>openEditor(null),'outline','Plus');
  const edit=action('Edit',()=>openEditor(active()),'outline');
  const remove=action('Delete',()=>{deleteScenario(active());refresh()},'outline');
  const summary=action('Summary sheet',()=>{
    p.message.textContent='';
    try{
      const out=targets();
      if(!out.length)throw Error('Choose result cells for the summary, such as B8 or B8:B10.');
      scenarioSummary(out);p.dialog.close();
    }catch(e){p.message.textContent=e.message}
  },'outline');
  function update(){
    preview.replaceChildren();description.textContent='';p.message.textContent='';
    const item=active();
    list.disabled=summary.disabled=edit.disabled=remove.disabled=p.ok.disabled=!item;
    if(!item){description.textContent='Add a scenario to save a set of input values.';return}
    const rows=[['Input','Current',item.name]];
    description.textContent=item.comment||'';
    try{
      const test=scenarioTrial(item);
      const row=addr=>[addr,trialText(model,addr)||'Blank',trialText(test,addr)||'Blank'];
      for(const {address} of item.inputs)rows.push(row(address));
      const output=targets();
      preview.append(trialGrid(rows));
      if(output.length)preview.append(trialGrid([['Result','Current',item.name],...output.map(row)]));
    }catch(e){p.message.textContent=e.message;p.ok.disabled=summary.disabled=true}
  }
  function refresh(item){
    list.replaceChildren(...(s.scenarios||[]).map((c,j)=>new Option(c.name,j)));
    if(list.length)list.selectedIndex=item?s.scenarios.indexOf(item):s.scenarioIndex??0;
    update();
  }
  let timer;
  list.onchange=update;
  results.oninput=()=>{clearTimeout(timer);timer=setTimeout(update,150)};
  p.dialog.addEventListener('close',()=>clearTimeout(timer));
  p.content.append(labelled('Saved scenario',[list]),group(add,edit,remove),description,
    labelled('Result cells',[results]),preview);
  p.footer.prepend(summary);
  refresh();p.open(list.disabled?add:list);
}
