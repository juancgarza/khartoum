"use strict";
function connectedPanel(){
  const target=book,ui=panel('Connected formulas','Done',apply);
  const root=ui.content,body=element('div','service-body'),nav=element('div','service-nav');
  ui.dialog.classList.add('service-dialog');
  const cancel=new AbortController(),fields=feeds.map(feed=>textInput(feed.name+' source',feedBinding(feed)?.formula||''));
  let selected='sources',busy=false;
  const tabs=[['sources','Worksheet data'],['web','Web requests'],['language','Languages']];
  const active=()=>ui.dialog.open&&target===book;
  const visible=key=>key==='web'?r=>r[0]==='WEBSERVICE':r=>r[0]!=='WEBSERVICE';
  const requests=()=>{
    const seen=new Map();
    for(const request of model.requests||[])if(!textFileRequest(request))seen.set(JSON.stringify(request),{request});
    for(const item of serviceBindings(book))seen.set(JSON.stringify(item.request),item);
    return [...seen.values()];
  };
  function apply(){
    if(busy)return false;
    saveFeedBindings(fields.map(f=>f.value));
  }
  function refresh(key){
    selected=key;
    nav.replaceChildren();body.replaceChildren();
    ui.message.textContent='';
    const rows=requests();
    for(const [id,label] of tabs){
      const button=action(label,()=>refresh(id));
      button.setAttribute('aria-pressed',String(id===key));
      const count=id==='sources'?0:rows.filter(v=>visible(id)(v.request)).length;
      if(count)button.append(element('small','',count));
      nav.append(button);
    }
    if(selected==='sources')drawSources();
    else drawRequests(rows.filter(v=>visible(selected)(v.request)));
  }
  function drawSources(){
    body.append(element('p','','Choose a table, a query, or a range with headers. An empty binding uses the table with the suggested name if it exists.'));
    const n=textFileRequests().length;
    if(n||book.textFiles?.length)body.append(action('Text file sources…'+(n?' · '+n+' missing':''),()=>{
      ui.dialog.close();textFilePanel();
    }));
    const choices=[['','Choose…']];
    for(const s of book.sheets){
      for(const table of s.tables||[])choices.push([table.name+'[#All]',table.name+' · '+s.name]);
      if(s.query)choices.push([absoluteTableRange([0,0,s.query.width-1,s.query.height-1],s.name),s.name+' · query']);
    }
    let area=rect();
    if(area[0]===area[2]&&area[1]===area[3]){
      const bounds=usedBounds();
      area=[0,0,bounds.x,bounds.y];
    }
    const range=absoluteTableRange(area,current().name);
    choices.splice(1,0,[range,'Selection · '+range]);
    for(const [i,feed] of feeds.entries()){
      const field=fields[i],box=element('div','service-source');
      field.placeholder=feed.name;field.spellcheck=false;
      const pick=selectInput('Choose '+feed.name,choices);
      pick.onchange=()=>{if(pick.value)field.value=pick.value;pick.value=''};
      const title=group(element('strong','',feed.op),element('span','grow'),element('code','',feed.name));
      box.append(title,element('small','',feed.hint),group(field,pick));
      if(feed.name==='PriceHistory'&&book.savedPrices?.length){
        const data=element('details','service-prices'),n=book.savedPrices.length;
        data.append(element('summary','',n+' saved price '+(n===1?'request':'requests')+' from Excel'),
          element('small','','A worksheet source overrides saved prices. Without one, the original requests use these offline values.'));
        for(const item of book.savedPrices){
          const label=element('code','',item.source);
          const count=element('small','',item.data.length/item.width+' rows');
          data.append(group(label,count));
        }
        data.append(action('Forget saved prices',()=>{forgetPrices();refresh('sources')},'outline'));
        box.append(data);
      }
      body.append(box);
    }
    body.append(element('small','','Bindings are stored as workbook names. An Excel file keeps the names and formulas. Excel uses its own services and add-ins when recalculating.'));
  }
  function drawRequests(rows){
    const web=selected==='web',offline=networkOff();
    const info=web?(offline?'Web requests are off on this site. Supply a local text file or paste the response.':
      'Only Load or Refresh sends a GET to the address shown. No cookies, redirects or workbook referrer. The address itself may include cell data.'):
      (offline?'Use an installed browser language model, a phrasebook or a result you enter here.':
      'Use a local phrasebook or a browser language model. Your browser may download the model when you request it. You can also enter a result.');
    body.append(element('p','',info));
    if(!rows.length){
      const empty=element('div','service-source');
      empty.append(element('strong','',web?'No requested addresses':'No pending translations'),
        element('code','',web?'=WEBSERVICE(A2)':'=TRANSLATE(A2,"es","en")'),
        element('small','','Recalculate the workbook to check for requests. Answers found in a phrasebook do not need a model.'));
      body.append(empty);
      return;
    }
    body.append(element('small','','Actions here apply immediately and save the result in this workbook. Use Forget to remove a saved response.'));
    const list=element('div','service-list');
    body.append(list);
    function card({request,text,failed}){
      const box=element('div','service-source'),saved=text!=null&&!failed;
      const status=element('span','service-status',saved?'Saved offline':failed?'Unavailable':'Blocked');
      if(saved)status.classList.add('ready');
      const result=element('div','service-result');
      const [op,input,from,to]=request;
      let address;
      if(web)try{address=serviceAddress(input)}catch{}
      const label=element('strong','',op+(to?'  ·  '+(from||'auto')+' → '+to:''));
      const display=web&&!address?input.replace(/^(https:\/\/)[^/]*@/i,'$1[credentials hidden]@'):address||input;
      box.append(group(label,element('span','grow'),status),element('code','service-input',display));
      if(saved){
        const preview=element('details'),summary=element('summary','','Saved result · '+Array.from(text).length.toLocaleString()+' characters');
        preview.append(summary,element('pre','',text));box.append(preview);
      }
      const controls=element('div','row service-actions');
      async function run(work){
        if(!active()||busy)return;
        ui.message.textContent='';busy=true;
        ui.ok.disabled=root.inert=true;status.textContent='Working…';
        let message='';
        try{
          const response=await work();
          if(!active())return;
          setServiceResult(request,response);
        }catch(err){
          if(!active())return;
          message=err.message||String(err);
          if(!saved&&work===download){
            setServiceResult(request,null,true);
            message+=' Check the address and browser permissions, or supply a local file.';
          }
        }finally{
          busy=false;ui.ok.disabled=root.inert=false;
          if(active()){
            const scroll=body.scrollTop;
            refresh(selected);body.scrollTop=scroll;
            ui.message.textContent=message;
          }
        }
      }
      const download=()=>webResponse(input,cancel.signal);
      if(web){
        const get=action(saved?'Refresh':'Load',()=>run(download),'outline','RefreshCw');
        get.disabled=!address;
        const file=element('input');file.type='file';file.hidden=true;
        file.setAttribute('aria-label','Local response file');
        file.onchange=()=>{if(file.files.length)run(()=>readResponse(file.files[0].stream()))};
        if(!offline)controls.append(get);
        controls.append(action('Use local file',()=>file.click(),'outline'),file);
      }else{
        const supported=op==='DETECTLANGUAGE'?globalThis.LanguageDetector:globalThis.Translator&&(from||globalThis.LanguageDetector);
        const device=action(op==='DETECTLANGUAGE'?'Detect on device':'Translate on device',()=>run(()=>onDeviceResult(request,cancel.signal,status)),'outline');
        device.disabled=!supported;
        if(!supported)box.append(element('small','','On-device processing is unavailable in this browser.'));
        controls.append(device);
      }
      const edit=action('Enter result',()=>{
        const field=textInput('Response text',text||'','textarea');field.rows=3;
        const save=action('Save result',()=>run(()=>field.value),'primary');
        result.replaceChildren(field,group(save,action('Cancel',()=>result.replaceChildren())));
        field.focus();
      },'outline');
      controls.append(edit);
      if(saved||failed)controls.append(action('Forget',()=>run(()=>null)));
      box.append(controls,result);
      return box;
    }
    let count=0;
    const more=()=>{
      for(const item of rows.slice(count,count+20))list.append(card(item));
      count+=20;
      if(count<rows.length){
        const next=action('Show more',()=>{next.remove();more()});
        list.append(next);
      }
    };
    more();
  }
  ui.dialog.addEventListener('close',()=>cancel.abort());
  ui.footer.querySelector('button').textContent='Cancel bindings';
  const edited=()=>fields.some((field,i)=>field.value!==String(feedBinding(feeds[i])?.formula||''));
  root.oninput=()=>{ui.ok.textContent=edited()?'Save bindings':'Done'};
  root.onchange=()=>root.oninput();
  root.append(nav,body);refresh(selected);ui.open(nav.firstChild);
}
