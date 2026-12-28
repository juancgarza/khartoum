'use strict';
function guardedFocus(task){
  const old=transferring;transferring=true;
  try{return task()}finally{transferring=old}
}
function resumeFunctionInput(ctx,updated){
  if(!ctx.input)return;
  const {input,start,end}=ctx;
  if(ctx.nested){
    input.focus({preventScroll:true});
    if(!updated){input.setSelectionRange(start,end);return}
    input.value=updated.text.slice(1);input.setSelectionRange(updated.caret-1,updated.caret-1);
    input.dispatchEvent(new Event('input'));return;
  }
  input.focus({preventScroll:true});
  if(updated){
    input.value=updated.text;input.setSelectionRange(updated.caret,updated.caret);
    input.dispatchEvent(new Event('input'));
  }else{
    input.setSelectionRange(start,end);updateEditor(input);
  }
}
function functionContext(input,call){
  const {index:i,a:anchor}=formulaHome||{index:book.index,a};
  let {x,y}=anchor;
  const text=input?input.value:displayedSource(x,y);
  const start=input?.selectionStart??text.length,end=input?.selectionEnd??start;
  let left='=',right='',args=[];
  if(call){
    left=text.slice(0,call.start);right=text.slice(call.end);
    args=call.args.slice();
  }else if(input&&text.startsWith('=')){
    left=text.slice(0,start)||'=';
    right=text.slice(Math.max(1,end));
  }else if(!input){
    const [l,t,r,d]=rect();
    if(l!==r||t!==d){
      x=l;y=d+1;
      if(y>=maxRows||raw(x,y))throw Error('Leave a blank cell below the selection.');
      args=[editorFormula('='+selectionAddress([l,t,r,d]),x,y).slice(1)];
    }
  }
  if(!editableCell(book.sheets[i],x,y))throw Error(ref(x,y)+' is locked on this protected sheet.');
  if(typeAsText(x,y,book.sheets[i]))throw Error('Change the cell format from Text before entering a formula.');
  return {i,x,y,input,start,end,left,right,args,active:call?.active||0,existing:!!call};
}
function functionInputKeys(input,e){
  if(e.isComposing||e.altKey)return false;
  if(!cmdKey(e)&&e.key==='F3'&&e.shiftKey){
    e.preventDefault();attempt(()=>guidedFunction(input));return true;
  }
  if(!cmdKey(e)||e.key.toLowerCase()!=='a'||input.selectionStart!==input.selectionEnd||typingText())return false;
  const call=functionAt(input.value,input.selectionStart,formulaHome?.index??book.index,true);
  if(!call||e.shiftKey&&call.args.length)return false;
  e.preventDefault();
  attempt(()=>{
    if(!e.shiftKey)return argumentDialog(call.item,functionContext(input,call));
    const names=inputDefinition(call.item,0).inputs.map(f=>f.name);
    const display=functionLabel(call.item);
    const value=display+'('+names.join(formulaSeparator()+' ')+')';
    input.setRangeText(value,call.start,call.end,'end');
    if(names.length){
      const first=call.start+display.length+1;
      input.setSelectionRange(first,first+names[0].length);
    }
    input.dispatchEvent(new Event('input'));
  });
  return true;
}
function guidedFunction(input=null){
  const single=rect();
  let call;
  if(input){
    const cursor=input.selectionStart,i=formulaHome?.index??book.index;
    const prev=input.value.slice(0,cursor).trimEnd().at(-1);
    const insert=prev===formulaSeparator()||/[=+*/^&-]/.test(prev);
    if(!insert)call=functionAt(input.value,cursor,i);
  }else if(single[0]===single[2]&&single[1]===single[3]){
    const text=displayedSource(a.x,a.y),outer=text.startsWith('=')&&functionFrames(text)[0];
    if(outer)call=functionAt(text,outer.open);
  }
  const ctx=functionContext(input,call);
  if(call)argumentDialog(call.item,ctx);
  else showFunctions({guided:ctx});
}
let functionFormId=0;
function argumentDialog(item,ctx){
  const {i,x,y}=ctx,label=functionLabel(item),separator=formulaSeparator();
  const bookAtOpen=book;
  const initial=ctx.existing?ctx.args:[];
  const original=book.sheets[i].rows[y]?.[x];
  const fields=element('div','arg-fields'),description=element('div','arg-hint');
  const expression=element('code','arg-expression'),result=element('div','arg-result');
  const address=sheetPrefix(book.sheets[i].name)+displayedAddress([x,y,x,y]);
  const formId=++functionFormId;
  let rows=[],definition,task,timer,updated,editor=false,active=0;
  const ui=panel('Function Arguments',ctx.input?'Insert in formula':'Apply formula',()=>{
    if(book!==bookAtOpen||book.sheets[i].rows[y]?.[x]!==original)throw Error('The cell changed. Reopen Function Arguments.');
    const value=read();
    if(ctx.input){updated=value;return}
    if(i!==book.index)throw Error('Return to '+book.sheets[i].name+' first.');
    editSheets(()=>commitCellText(x,y,typedEntry(value.text,x,y)));
    select(x,y);
  });
  ui.dialog.classList.add('argument-panel');
  ui.heading.append(element('span','arg-target',address));
  const intro=element('div','arg-intro');
  const summary=element('span','',item.description.split(/(?<=\.)\s+/)[0]);
  if(item.description.length>summary.textContent.length||item.description.length>150){
    const more=element('details');
    more.append(element('summary','',item.group+' · About this function'),element('span','',item.description));
    intro.append(element('strong','',label),more);
  }else intro.append(element('strong','',label),summary);
  result.setAttribute('role','status');
  const output=element('section','arg-output');
  const inner=ctx.nested||ctx.left!=='='||!!ctx.right;
  output.append(element('small','',inner?label+' result':'Formula result'),result,expression);
  const add=action('Add argument',()=>{
    const next=entries(),at=next.length-definition.tail;
    next.splice(at,0,...Array(definition.group).fill(''));
    draw(next);rows[at].input.focus();schedule();
  },'outline','Plus');
  const remove=action('Remove last',()=>{
    const next=entries(),at=next.length-definition.tail-definition.group;
    next.splice(at,definition.group);draw(next);rows[Math.min(at,rows.length-1)]?.input.focus();schedule();
  },'outline','Minus');
  const nested=action('Insert function…',()=>editNested(active),'outline','SquareFunction');
  const controls=group(add,remove,nested);
  function editNested(j){
    const input=rows[j]?.input;
    if(!input)return;
    const start=input.selectionStart,end=input.selectionEnd;
    const text=input.value,open='='+text;
    const call=start===end?functionAt(open,start+1,i):null;
    const parent=(ctx.parent||'')+ctx.left+label+'('+entries().slice(0,j).map(v=>v+separator).join('');
    const child={i,x,y,input,start,end,nested:true,parent,existing:!!call,
      left:call?open.slice(0,call.start):'='+text.slice(0,start),
      right:call?open.slice(call.end):text.slice(end),
      args:call?call.args.slice():[],active:call?.active||0};
    if(call)argumentDialog(call.item,child);
    else showFunctions({guided:child});
  }
  function entries(){return rows.map(row=>row.input.value)}
  function read(){
    const args=entries().map((value,j)=>{
      if(initial[j]===value)return value;
      return value.trim().replace(/^=/,'');
    });
    // An omitted final argument is different from ending a call with a
    // comma, e.g. IF(FALSE,1) versus IF(FALSE,1,). Keep explicit omissions.
    while(args.length&&!args.at(-1).trim()&&!(args.length===initial.length&&!initial.at(-1)?.trim()))args.pop();
    const body=label+'('+args.join(separator)+')';
    const call=functionFrames(body)[0];
    if(!call||call.end!==body.length||call.close==null||call.commas.length!==Math.max(0,args.length-1))
      throw Error('Use one expression per field. Check quotes, '+(separator===','?'commas':'semicolons')+' and parentheses.');
    const text=ctx.left+body+ctx.right;
    if(text.length>8192)throw Error('Keep formulas within 8,192 characters.');
    return {args,text,body,caret:ctx.left.length+body.length};
  }
  function draw(values){
    fields.replaceChildren();
    definition=inputDefinition(item,values.length);
    const min=inputDefinition(item,0).inputs.length;
    const {inputs,group:step,multiple}=definition;
    if(inputs.length>255)throw Error('Use up to 255 arguments.');
    controls.hidden=!inputs.length;
    add.hidden=remove.hidden=!multiple;
    add.disabled=inputs.length+step>255;
    remove.disabled=inputs.length-step<min;
    rows=inputs.map(({name,help,optional},j)=>{
      const row=element('div','arg-row'),caption=element('label','',name),input=textInput(name,values[j]??'','textarea');
      input.id='fn-value-'+formId+'-'+j;input.spellcheck=false;
      input.placeholder=optional?'Optional':'Value or reference';
      caption.htmlFor=input.id;
      const value=element('span','arg-value');
      const pick=button('Select range for '+name,'Grid2X2',()=>pickArgumentRange(ctx,ui,input,schedule));
      pick.type='button';pick.className='arg-pick';
      row.append(caption,input,pick,value);fields.append(row);
      input.onfocus=()=>{
        active=j;
        description.replaceChildren(element('b','',name),document.createTextNode('  '+(help||'Enter an expression, cell reference or quoted text.')));
      };
      const size=()=>{input.rows=Math.min(4,input.value.split('\n',4).length)};
      input.wrap='off';size();
      input.oninput=()=>{size();schedule()};
      input.onkeydown=e=>{
        if(e.isComposing)return;
        if(e.key==='Enter'&&!cmdKey(e)){
          if(e.shiftKey)return;
          e.preventDefault();
          if(e.altKey){input.setRangeText('\n',input.selectionStart,input.selectionEnd,'end');input.oninput()}
          else ui.form.requestSubmit();
          return;
        }
        if(e.key==='F3'&&e.shiftKey&&!e.altKey&&!cmdKey(e)){
          e.preventDefault();editNested(j);return;
        }
        if(e.key==='F4'){
          e.preventDefault();
          const [next,start,end]=cycleEditorReference('='+input.value,input.selectionStart+1,input.selectionEnd+1,ctx);
          input.value=next.slice(1);input.setSelectionRange(start-1,end-1);schedule();
        }
      };
      return {value,input};
    });
    if(!inputs.length)fields.append(element('small','','This function needs no arguments.'));
  }
  function stop(){clearTimeout(timer);task?.abort();task=null}
  async function preview(value,request){
    try{
      const scope=argumentPreviewInputs(ctx,item,value);
      const output=await previewFunction(ctx,scope.formula,scope.values,request.signal);
      if(request!==task)return;
      showFunctionResult(result,output.result);
      for(const [j,row] of rows.entries()){
        const values=output.values[j];
        row.value.title=row.value.textContent=argumentSample(values);
        row.value.classList.toggle('formula-error',values?.[0]?.type===16);
      }
    }catch(e){
      if(request===task)result.textContent='Preview unavailable · '+(e.message||String(e));
    }finally{if(request===task)result.removeAttribute('aria-busy')}
  }
  function schedule(){
    stop();ui.message.textContent='';
    for(const row of rows)row.value.title=row.value.textContent='';
    result.removeAttribute('aria-busy');
    let value;
    try{value=read()}catch(e){
      expression.textContent='';result.textContent=e.message;return;
    }
    expression.textContent=value.text;
    if(!value.args.length&&definition.inputs.some(f=>!f.optional)){
      result.textContent='Enter an argument to see a preview.';return;
    }
    result.setAttribute('aria-busy','true');result.textContent='Calculating…';
    task=new AbortController();
    timer=setTimeout(()=>preview(value,task),150);
  }
  draw(item.args.length||ctx.existing?ctx.args:[]);
  ui.content.append(intro,fields,controls,description,output);
  if(!ctx.input)ui.footer.prepend(action('Edit in formula bar',()=>{
    try{updated=read();editor=true;ui.dialog.close()}catch(e){ui.message.textContent=e.message}
  },'outline'));
  ui.dialog.onclose=()=>{
    stop();ui.dialog.remove();
    if(ctx.input)resumeFunctionInput(ctx,updated);
    else if(editor){
      select(x,y);bar.focus();bar.value=updated.text;
      bar.setSelectionRange(updated.caret,updated.caret);
      bar.dispatchEvent(new Event('input'));
    }else focusGrid();
  };
  $('argument').hidden=tips.hidden=true;
  guardedFocus(()=>ui.open(rows[ctx.active]?.input||rows[0]?.input||ui.ok));
  schedule();
}
