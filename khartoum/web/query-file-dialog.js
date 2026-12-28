'use strict';
function queryFileSample(title,frame){
  const details=element('details'),summary=element('summary','',title);
  details.append(summary);
  details.ontoggle=()=>{
    if(details.open&&details.childElementCount===1)details.append(filePreview(frame));
  };
  return details;
}
function queryFileReview(preview,body){
  const links=[],{snapshots,results}=preview;
  const total=results.reduce((n,r)=>n+r.targets.length,0);
  const number=n=>n.toLocaleString();
  const show=raw=>{
    if(raw===undefined)return 'No row';
    if(raw==='')return 'Null';
    if(raw==='s')return 'Empty text';
    const value=transformText(raw);
    return raw[0]==='s'?'“'+value+'”':value;
  };
  body.append(element('p','','Connect saves all rows of the chosen inputs in this workbook. Check the tables you want to link. Their current cells stay in place until you refresh.'));
  const counts=group();
  counts.classList.add('reconnect-counts');
  const changed=results.flatMap(r=>r.targets).reduce((n,t)=>n+(t.changed||0),0);
  for(const [label,value] of [['Queries',results.length],['Saved tables',total],['Changed cells',changed]]){
    const node=element('div');
    node.append(element('small','',label),element('strong','',number(value)));
    counts.append(node);
  }
  body.append(counts);
  for(const {record,frame,targets,errors} of results.slice().sort((a,b)=>b.targets.length-a.targets.length)){
    const item=element('div','query-file-card'),size=transformShape(frame);
    const title=group(element('b','',record.name),element('div','grow'),element('small','',number(size.rows)+' rows × '+size.cols));
    item.append(title);
    if(errors)item.append(element('small','problem',number(errors)+' errors in this result. Review the steps before refreshing.'));
    if(!targets.length)item.append(element('small','','Connection only'));
    for(const {link,problem,changed,total,samples} of targets){
      if(problem){
        item.append(element('small','problem',link.table+' · Cannot link. '+problem));
        continue;
      }
      const check=checkBox('Link '+link.table);
      links.push({name:link.table,el:check.el});
      const info=changed?number(changed)+' of '+number(total)+' cells differ':number(total)+' cells match';
      const ref=element('small',changed?'changed':'',link.sheet+' · '+info);
      item.append(group(check.row,ref));
      if(samples.length){
        const details=element('details');
        details.append(element('summary','','Compare saved and proposed values'));
        const grid=element('div','query-grid file-sample'),table=element('table');
        const head=table.createTHead().insertRow(),body=table.createTBody();
        for(const label of ['Cell','Saved','Proposed'])head.append(element('th','',label));
        for(const {cell,before,after} of samples){
          const row=body.insertRow();
          for(const value of [cell,show(before),show(after)]){
            const td=row.insertCell();
            td.textContent=value.length>100?value.slice(0,99)+'…':value;
            td.title=value;
          }
        }
        grid.append(table);details.append(grid);
        if(changed>samples.length)details.append(element('small','','First five differences in worksheet order.'));
        item.append(details);
      }
    }
    item.append(queryFileSample('Preview output',frame));
    for(const entry of snapshots.filter(e=>e.name===record.name)){
      const label=entry.source.name+' · '+number(transformShape(entry.source.frame).rows)+' input rows';
      item.append(queryFileSample('Snapshot · '+label,entry.source.frame));
      if(entry.hidden)item.append(element('small','changed','The source includes hidden or filtered cells.'));
      if(entry.recalculated)item.append(element('small','','The source was recalculated locally.'));
    }
    body.append(item);
  }
  if(links.length>1){
    const choose=checkBox('Link all available tables');
    choose.el.onchange=()=>{for(const l of links)l.el.checked=choose.el.checked;choose.el.indeterminate=false};
    for(const l of links)l.el.onchange=()=>{
      const count=links.filter(c=>c.el.checked).length;
      choose.el.checked=count===links.length;
      choose.el.indeterminate=!!count&&count<links.length;
    };
    counts.after(choose.row);
  }
  return ()=>new Set(links.filter(l=>l.el.checked).map(l=>l.name));
}
function reconnectQueryDialog(parent){
  const pending=pendingQueryFiles.get(book);
  if(!pending)throw Error('Open the original Excel file to reconnect its queries.');
  const names=new Set(pending.waiting.map(c=>c.name)),choices=[],pickers=new Map();
  let controller,preview,linked;
  const ui=panel('Reconnect files','Preview results',async()=>{
    if(preview){
      const {connections,tables}=connectQueryFiles(preview,linked());
      parent.dialog.close();
      notice('Connected '+connections+' · Linked tables '+tables+' · Saved values kept');
      return;
    }
    controller=new AbortController();
    const files=new Map([...pickers].map(([key,p])=>[key,p.file.files[0]]));
    selection.disabled=true;
    try{
      const result=await previewQueryFiles(pending,names,files,controller.signal,note=>status.textContent=note);
      if(!ui.dialog.open||controller.signal.aborted)return false;
      review.replaceChildren();
      linked=queryFileReview(result,review);preview=result;
      selection.hidden=true;review.hidden=false;back.hidden=false;
      ui.heading.textContent='Review connections';ui.ok.textContent='Connect queries';
      ui.content.scrollTop=0;
      back.focus({preventScroll:true});
    }finally{selection.disabled=false;status.textContent=''}
    return false;
  });
  ui.dialog.classList.add('query-reconnect');
  const status=element('small','reconnect-status');status.setAttribute('role','status');
  const selection=element('fieldset','query-options'),review=element('div','query-options');
  selection.setAttribute('aria-label','Choose queries and files');
  review.hidden=true;
  const back=action('Back',()=>{
    preview=linked=null;
    review.replaceChildren();review.hidden=true;back.hidden=true;
    selection.hidden=false;ui.content.scrollTop=0;
    ui.heading.textContent='Reconnect files';ui.ok.textContent='Preview results';
    ui.message.textContent='';ui.ok.focus({preventScroll:true});
  },'outline','ArrowLeft');
  back.hidden=true;ui.footer.prepend(back);
  const items=element('div','reconnect-choices'),inputs=element('div','query-options'),count=element('small');
  const all=action('Select all',()=>select(true),'outline'),none=action('Clear',()=>select(false),'outline');
  selection.append(element('p','','Choose local files for the imported Excel queries. Khartoum never opens the original paths. Previewing reads the files on this device and leaves the workbook unchanged.'),
    group(element('b','','Queries'),count,element('div','grow'),all,none),items,inputs);
  function select(value){
    names.clear();
    if(value)for(const c of pending.waiting)names.add(c.name);
    update();
  }
  for(const c of pending.waiting){
    const check=checkBox(c.name,true),needed=element('small','','Required');
    check.el.onchange=()=>{if(check.el.checked)names.add(c.name);else names.delete(c.name);update()};
    choices.push({record:c,check:check.el,needed});
    items.append(group(check.row,needed));
  }
  function update(){
    ui.message.textContent='';
    const {required,inputs:groups}=requestedQueryInputs(pending,names);
    ui.ok.disabled=!required.size;
    count.textContent=required.size+' of '+pending.waiting.length;
    for(const choice of choices){
      choice.check.checked=required.has(choice.record);
      choice.check.disabled=choice.check.checked&&!names.has(choice.record.name);
      choice.needed.hidden=!choice.check.disabled;
    }
    inputs.replaceChildren();
    let index=0;
    for(const [key,entries] of groups){
      const {name,pick}=entries[0].source;
      if(!pickers.has(key)){
        const file=textInput('Choose file for '+name,'','file');
        file.accept=pick.format==='book'?officeXMLPicker:'.csv,.tsv,.txt';
        file.onchange=()=>{ui.message.textContent=''};
        pickers.set(key,{file});
      }
      const {file}=pickers.get(key),card=element('div','query-file-card');
      const detail=entries.map(({source:{pick},record})=>record.name+' · '+
        (pick.format==='book'?pick.object+' “'+pick.item+'”':documentDescription(pick))).join('\n');
      const keyNumber=++index;
      card.append(element('b','',keyNumber+' · '+name),element('small','reconnect-detail',detail),file);
      inputs.append(card);
    }
  }
  ui.content.append(selection,review);
  ui.message.before(status);
  ui.dialog.addEventListener('close',()=>controller?.abort(),{once:true});
  update();ui.open();
}
