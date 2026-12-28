"use strict";
function flashDialog(){
  const defaults=flashDefaults(),drafts=new Map(),pageSize=8;
  const source=textInput('Source range',defaults.source),target=textInput('Destination column',defaults.target);
  const header=checkBox('Header row',defaults.header);
  const summary=element('small','flash-status'),recipe=element('div','flash-recipe');
  const table=element('div','flash-preview'),position=element('small');
  const previous=action('Previous',()=>{page--;draw()}),next=action('Next',()=>{page++;draw()});
  const pager=group(previous,position,next,flexSpace());
  const reset=action('Reset examples',()=>{drafts.clear();draw();refresh()});
  pager.append(reset);
  let page=0,data,plan,result,controller,timer,visible=new Map();
  const ui=panel('Flash Fill','Fill cells',()=>{
    if(!plan)throw Error('Preview a matching pattern before filling.');
    applyFlashFill(plan);
  });
  ui.dialog.classList.add('flash-dialog');summary.setAttribute('role','status');
  const top=group(labelled('Source range',[source]),labelled('Destination column',[target]),header.row);
  top.classList.add('flash-source');
  ui.content.append(top,element('small','','Type an example in any empty row. Check the suggestions before filling. Only blank visible cells receive text.'),
    table,pager,recipe,summary);
  function update(){
    reset.disabled=!drafts.size;
    for(const [i,field] of visible){
      const example=drafts.get(i),suggested=result?.values[i]||'';
      field.placeholder=suggested||'Add example';
      field.classList.toggle('prediction',!!suggested&&!example);
      field.setAttribute('aria-description',suggested&&!example?'Suggested text '+suggested:'Example');
      field.title=example||suggested;
    }
  }
  function draw(){
    table.replaceChildren();visible.clear();
    pager.hidden=!data;
    if(!data)return;
    const first=page*pageSize,end=Math.min(first+pageSize,data.lines.length);
    const output=col(data.target),head=element('div','flash-labels');
    head.append(element('b','','Row'),element('b','',data.ids.map(col).join(' · ')),element('b','',output+' · Result'));
    table.append(head);
    for(let i=first;i<end;i++){
      const {y,fields,answer}=data.lines[i],name=ref(data.target,y),row=element('div','flash-row');
      const sourceText=fields.join('  ·  '),text=element('span','',sourceText);
      text.title=sourceText;
      row.append(element('code','',y+1),text);
      if(answer){
        const existing=element('span','flash-example',answer);
        existing.title='Existing example in '+name+' · '+answer;row.append(existing);
      }else{
        const field=textInput('Example for '+name,drafts.get(i)||'');
        field.maxLength=256;
        field.oninput=()=>{
          if(field.value)drafts.set(i,field.value);else drafts.delete(i);
          refresh(220);
        };
        field.onkeydown=e=>{
          if(e.key==='Enter'){
            e.preventDefault();
            if(!visible.has(i+1)&&end<data.lines.length&&i===end-1){page++;draw()}
            (Array.from(visible).find(([k])=>k>i)?.[1]||ui.ok).focus();
            refresh();
          }
        };
        row.append(field);visible.set(i,field);
      }
      table.append(row);
    }
    previous.disabled=page===0;next.disabled=end>=data.lines.length;
    position.textContent=(first+1)+'–'+end+' of '+data.lines.length;
    update();
  }
  function invalidate(){
    clearTimeout(timer);controller?.abort();ui.ok.disabled=true;
    plan=null;result=null;summary.textContent='';ui.message.textContent='';recipe.replaceChildren();
    update();
  }
  function refresh(delay=0){
    invalidate();
    if(!data)return;
    const answers=data.input.answers.slice();
    for(const [index,text] of drafts)answers[index]=text;
    const count=answers.filter(Boolean).length;
    if(!count){summary.textContent='Enter one example to start.';return}
    const owner=current(),revision=storageState.latest;
    const request=new AbortController();controller=request;
    summary.textContent='Checking '+count+(count===1?' example…':' examples…');
    timer=setTimeout(async()=>{
      try{
        const fitted=await transformInWorker({...data.input,answers},request.signal,0,true);
        if(request.signal.aborted||!ui.dialog.open)return;
        result=fitted;
        for(const p of result.parts)recipe.append(element('code','',flashLabel(p,data.ids)));
        const edits=[];
        let missing=0;
        data.lines.forEach(({y,answer},i)=>{
          if(answer)return;
          const value=result.values[i];
          if(value)edits.push({y,value});else missing++;
        });
        if(!edits.length)throw Error('No matching cells. Try another example in an empty row.');
        plan={target:data.target,owner,revision,edits};
        summary.textContent=count+(count===1?' example':' examples')+' · '+edits.length.toLocaleString('en-US')+
          (edits.length===1?' cell to fill':' cells to fill')+(missing?' · '+missing+' left blank':'');
        ui.ok.disabled=false;update();
      }catch(e){
        if(request.signal.aborted)return;
        summary.textContent='';ui.message.textContent=e.message;
      }
    },delay);
  }
  function read(){
    drafts.clear();page=0;data=null;invalidate();
    try{
      data=flashInput(source.value,target.value,header.el.checked);
      draw();refresh();
    }catch(e){draw();ui.message.textContent=e.message}
  }
  top.oninput=read;
  ui.dialog.addEventListener('close',()=>{controller?.abort();clearTimeout(timer)});
  read();ui.open(visible.values().next().value||source);
}
