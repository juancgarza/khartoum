'use strict';
// The worksheet owns access to history. A tool can receive one chosen
// snapshot. Version keys, lists and the IndexedDB connection stay local.
async function savedVersionIndex(id){
  await storageState.pending;
  const db=await localDB();
  // Older libraries keep the whole workbook in each version. Project the
  // metadata a record at a time instead of retaining every workbook.
  const index=db.transaction('versions').objectStore('versions').index('book');
  const versions=[];
  await new Promise((resolve,reject)=>{
    const query=index.openCursor(IDBKeyRange.only(id));
    query.onerror=()=>reject(query.error);
    query.onsuccess=()=>{
      const cursor=query.result;
      if(!cursor){resolve();return}
      const {key,label,at,automatic}=cursor.value;
      versions.push({key,id,label,at,automatic});
      cursor.continue();
    };
  });
  return versions.sort((a,b)=>b.at-a.at);
}
async function savedVersionFile(item){
  if(item.example instanceof File&&item.id===book._id)return item.example;
  const db=await localDB();
  const v=await requestResult(db.transaction('versions').objectStore('versions').get(item.key));
  if(!v||v.id!==item.id||v.id!==book._id||v.at!==item.at||v.label!==item.label)
    throw new WorkbookToolError('This version is no longer available. Choose a version from the current workbook.');
  const file=new File([v.data],v.label+'.khartoum',{type:'application/json',lastModified:v.at});
  if(!agentFileSpec(file))throw new WorkbookToolError('Choose a nonempty version up to 64 MiB.');
  return file;
}
function savedVersionTime(item){
  return new Date(item.at).toLocaleString(undefined,{dateStyle:'medium',timeStyle:'medium'});
}
function pickSavedBaseline(button,accept){
  const access=agentRevision(),id=book._id;
  const ui=panel('Choose a saved version',null);
  const active=()=>ui.dialog.open&&button.closest('dialog')?.open&&button.isConnected;
  const guard=()=>{
    if(!active()||!sameAgentRevision(access)||id!==book._id)throw Error('The workbook changed. Choose the version again.');
  };
  const fail=error=>{
    if(active())ui.message.textContent=error.message||'Local versions are unavailable in this browser.';
  };
  ui.dialog.classList.add('library-dialog');
  const info=element('p','','Choose a version of '+book.name+' on this device. This supplies a copy for comparison and leaves the open workbook unchanged.');
  const search=textInput('Find a saved version','','search'),list=element('div','book-list');
  let items,busy=false;
  function draw(){
    list.replaceChildren();
    const needle=search.value.trim().toLowerCase();
    for(const item of items){
      const when=savedVersionTime(item);
      if(needle&&!item.label.toLowerCase().includes(needle)&&!when.toLowerCase().includes(needle))continue;
      const row=element('div','library-row'),body=element('div','library-body');
      const title=element('b','',item.label);title.title=item.label;
      body.append(title,element('small','',when));
      const choose=action('Use',async btn=>{
        if(busy)return;
        busy=btn.disabled=true;
        try{
          guard();
          const file=await savedVersionFile(item);
          guard();
          ui.dialog.close();accept(file);
        }catch(error){fail(error)}
        finally{busy=btn.disabled=false}
      },'outline');
      choose.setAttribute('aria-label','Use '+item.label+' · '+when);
      row.append(body,choose);list.append(row);
    }
    if(!list.childElementCount)list.append(element('p','',items.length?'No versions match.':
      'No saved versions yet. Open the workbook menu and choose Save a version… before editing.'));
  }
  ui.content.append(info,search,list);ui.open(search);
  list.append(element('small','','Reading versions…'));
  savedVersionIndex(id).then(result=>{
    guard();items=result;search.oninput=draw;draw();
  }).catch(error=>{list.replaceChildren();fail(error)});
}

// This is a local worksheet shortcut. The CLI, model, WebMCP and recipes
// have no history reader or ability to select another snapshot.
function historyQuestion(input,{sheet,anchor,area}){
  const text=input.trim().replace(/^¿/,'').replace(/[?？]$/,'').trim().replace(/\s+/g,' ');
  const match=text.match(/^(?:when did (.+?) (?:last )?change|when was (.+?) (?:last )?(?:edited|changed)|show (?:the )?(?:change )?history (?:of|for) (.+)|cu[aá]ndo cambi[oó] (.+)|(?:muestra|ver) (?:el )?historial de (.+))$/i);
  if(!match)return;
  const key=match.slice(1).find(Boolean);
  if(/^(?:(?:this|the) cell|(?:esta|la) celda)$/i.test(key))return anchor;
  if(/^(?:the selection|this range|la selecci[oó]n|este rango)$/i.test(key))return area;
  const cells=key.replace(/^(?:(?:the )?cell|(?:la )?celda) /i,'');
  agentRequire(/^\$?[a-z]{1,3}\$?[1-9]\d{0,6}(?::\$?[a-z]{1,3}\$?[1-9]\d{0,6})?$/i.test(cells),
    'Choose a cell or range on the selected sheet for local history.');
  const range=quoteSheet(sheet)+'!'+cells.toUpperCase();
  agentScope({sheets:[sheet]}).area(range);
  return range;
}
