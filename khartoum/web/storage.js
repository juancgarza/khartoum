"use strict";
// A small localStorage cache keeps the common case synchronous, including
// file:// reloads. IndexedDB holds separate documents and immutable versions.
const storageState={
  database:null,writer:newDocumentId(),heads:new Map(),pending:Promise.resolve(),
  latest:null,volatile:false,opening:false,broken:false,
};
function localDB(){
  if(!storageState.database){
    storageState.database=new Promise((resolve,reject)=>{
      const request=indexedDB.open(key+'.library',1);
      request.onupgradeneeded=()=>{
        const db=request.result;
        db.createObjectStore('books',{keyPath:'id'});
        db.createObjectStore('summary',{keyPath:'id'});
        db.createObjectStore('versions',{keyPath:'key'}).createIndex('book','id');
      };
      request.onsuccess=()=>{
        request.result.onversionchange=()=>{request.result.close();storageState.database=null};
        resolve(request.result);
      };
      request.onerror=()=>reject(request.error);
      request.onblocked=()=>reject(Error('Close other Khartoum windows to update storage.'));
    });
  }
  return storageState.database;
}
function requestResult(req){
  return new Promise((resolve,reject)=>{
    req.onsuccess=()=>resolve(req.result);
    req.onerror=()=>reject(req.error);
  });
}
function finished(tx){
  return new Promise((resolve,reject)=>{
    tx.oncomplete=()=>resolve();
    tx.onabort=()=>reject(tx.error||Error('Storage write cancelled.'));
    tx.onerror=()=>reject(tx.error||Error('Could not save workbook.'));
  });
}
function newDocumentId(){
  if(crypto.randomUUID)return crypto.randomUUID();
  return Array.from(crypto.getRandomValues(new Uint8Array(16)),n=>n.toString(16).padStart(2,'0')).join('');
}
function docId(s=book){return s._id??=newDocumentId()}
function headKey(id){return key+'.head.'+id}
function markSaved(message,ok){
  saved=ok;
  const status=$('saved');
  status.innerHTML=icon(ok?'CircleCheck':'History');status.append(message);
  status.title='Local workbooks and versions on this device';
}
function cacheBook({id,revision,data},withData){
  // The body is already JSON. Avoid a second escaping pass on every edit.
  const prefix=JSON.stringify({khCache:1,id,revision}).slice(0,-1);
  localStorage.setItem(key,prefix+',"snapshot":'+(withData?data:'null')+'}');
}
function archive(store,record,label,automatic=false){
  const key=newDocumentId();
  store.put({key,id:record.id,at:Date.now(),label,automatic,data:record.data});
  return key;
}
async function persistRecord(record){
  const db=await localDB();
  const tx=db.transaction(['books','summary','versions'],'readwrite');
  const store=tx.objectStore('books'),summary=tx.objectStore('summary'),versions=tx.objectStore('versions');
  const read=store.get(record.id);
  read.onsuccess=()=>{
    const prior=read.result,now=Date.now();
    const conflict=prior&&record.base!==prior.revision&&prior.writer!==record.writer;
    const changed=prior&&prior.data!==record.data;
    let checkpoint=prior?.checkpoint||0;
    if(changed&&(conflict||now-checkpoint>3*60*1000)){
      archive(versions,prior,conflict?'Before another tab saved':'Automatic version',true);
      checkpoint=now;
      const request=versions.index('book').getAll(record.id);
      request.onsuccess=()=>{
        const automatic=request.result.filter(v=>v.automatic).sort((a,b)=>b.at-a.at);
        for(const item of automatic.slice(10))versions.delete(item.key);
      };
    }
    const {data,base,...meta}=record;
    summary.put({...meta,bytes:data.length});
    store.put({...meta,data,checkpoint});
  };
  await finished(tx);
}
function save(){
  if(liveLink&&!liveLink.updating)stopFollowing('Live updates paused');
  if(storageState.opening)return;
  let id=docId(),base=storageState.heads.get(id);
  // A stale window can continue editing, but gets an independent document.
  try{
    const latest=localStorage.getItem(headKey(id));
    if(base&&latest&&latest!==base){
      book._id=id=newDocumentId();base=null;
      book.name=book.name+' (copy)';
      $('title').textContent=book.name;document.title=book.name+' · Khartoum';
      notice('Another tab saved this workbook. Your edits are in a separate copy.');
    }
  }catch{}
  const record={id,writer:storageState.writer,revision:newDocumentId(),base,name:book.name,sheets:book.sheets.length,at:Date.now(),data:serializeBook()};
  storageState.heads.set(id,record.revision);
  storageState.latest=record;
  storageState.volatile=true;
  let cached=false;
  try{
    if(record.data.length<=2000000){cacheBook(record,true);cached=true}
    localStorage.setItem(headKey(id),record.revision);
  }catch{}
  storageState.volatile=!cached;
  markSaved(cached?'Saved locally':'Saving…',cached);
  storageState.pending=storageState.pending.then(async()=>{
    try{
      await persistRecord(record);
      if(storageState.latest!==record)return;
      if(!cached){
        try{
          cacheBook(record,false);localStorage.setItem(headKey(record.id),record.revision);
        }catch{
          markSaved('Saved in library',true);storageState.volatile=false;return;
        }
      }
      markSaved('Saved locally',true);storageState.volatile=false;
    }catch{
      if(storageState.latest===record){
        if(!cached){
          try{cacheBook(record,true);cached=true}catch{}
        }
        storageState.volatile=!cached;
        markSaved(cached?'Saved in browser':'Session only',cached);
      }
    }
  });
}
async function savedDocument(id){
  await storageState.pending;
  const db=await localDB();
  const record=await requestResult(db.transaction('books').objectStore('books').get(id));
  if(!record)throw Error('The requested workbook could not be found.');
  return record;
}
function restoreRecord(record,initial=false){
  const next=validateWorkbook(decodeBook(JSON.parse(record.data)));
  next._id=record.id;storageState.heads.set(record.id,record.revision);
  if(initial){
    book=next;a=initialGridPoint(current());b={...a};
    compute();render();storageState.latest=record;
    markSaved('Saved locally',true);
  }else loadBook(next,record.id);
}
function initialBook(){
  let stored;
  try{stored=localStorage.getItem(key)}catch{}
  if(!stored&&!originalSnapshot)return null;
  try{
    if(!stored)return {initial:validateWorkbook(decodeBook(snapshotWorkbook())),legacy:true};
    const item=JSON.parse(stored);
    const isCache=item.khCache===1;
    if(isCache&&!item.snapshot)return {load:item.id};
    const initial=validateWorkbook(decodeBook(isCache?item.snapshot:item));
    if(isCache){
      initial._id=item.id;
      storageState.heads.set(item.id,item.revision);
      storageState.latest={id:item.id,revision:item.revision,name:initial.name,sheets:initial.sheets.length,data:serializeBook(initial)};
    }
    return {initial,legacy:!isCache};
  }catch{
    return {broken:true};
  }
}
function startWorkbook(){
  const initial=initialBook();
  $('saved').onclick=()=>localLibrary(false);
  function recover(){
    book=demo();a={x:3,y:9};b={...a};compute();render();
    markSaved('Recovery mode',false);storageState.broken=true;
    notice('Could not restore the last file. Check Local workbooks or open a downloaded copy.');
  }
  function ready(){
    storageState.opening=false;$('app').inert=false;
    focusGrid();window.khartoumReady=true;initStudio();
  }
  if(initial?.load){
    storageState.opening=true;$('app').inert=true;markSaved('Opening…',false);
    savedDocument(initial.load).then(record=>restoreRecord(record,true)).catch(recover).finally(ready);
    return;
  }
  if(initial?.broken){recover();ready();return}
  try{
    if(initial?.initial){book=initial.initial;a=initialGridPoint(current());b={...a}}
    compute();render();
    if(!initial||initial.legacy)save();
    else{
      markSaved('Saved locally',true);
      // Rebuild a missing database entry after an immediate tab close.
      const record=storageState.latest;
      storageState.pending=localDB().then(async db=>{
        const prior=await requestResult(db.transaction('summary').objectStore('summary').get(record.id));
        if(!prior||prior.revision!==record.revision&&localStorage.getItem(headKey(record.id))===record.revision)
          await persistRecord({...record,at:Date.now(),writer:storageState.writer,base:prior?.revision});
      }).catch(()=>{});
    }
  }catch{recover()}
  ready();
  if(initial?.legacy&&originalSnapshot&&!storageState.broken){
    const intro=document.getElementById('kh-program');
    if(book.name==='Matinee'&&intro?.hasAttribute('data-ask-tour')&&tableByName('BoxOffice')){
      goTo('Orders!E3');
      agentWorkbench('questions',{receiptGuide:true});
    }else if(book.name==='Matinee-Revised'&&intro?.hasAttribute('data-changes-tour')&&tableByName('BoxOffice')){
      goTo('Orders!E22');
      agentWorkbench('versions',{versionBefore:comparisonBook('Original Matinee',matineeWorkbook())});
    }else if(book.name==='Nightfall'&&intro?.hasAttribute('data-nightfall-tour')){
      goTo('Dispatch!E5');agentWorkbench('changes',{nightfall:true});
    }else if(book.name==='Standby'&&intro?.hasAttribute('data-spills-tour')){
      goTo('Standby!A7');inspectSpill();
    }else if(book.name==='Intermission'&&intro?.hasAttribute('data-investigate-tour')){
      goTo('Statement!E5');agentWorkbench('investigate',{investigationTour:true});
    }else if(book.name==='Intermission'&&intro?.hasAttribute('data-issues-tour')){
      goTo('Statement!E5');agentWorkbench('issues',{issueTour:true});
    }else if(book.name==='Encore-Earlier'&&intro?.hasAttribute('data-history-tour')){
      goTo('Settlement!E5');showChanges({example:true});
    }else if(book.name==='Encore'&&intro?.hasAttribute('data-range-tour')){
      goTo('Settlement!A5:E8');
      agentWorkbench('rangeCompare',{rangeTour:true});
    }else if(book.name==='Encore'&&(intro?.hasAttribute('data-encore-tour')||intro?.hasAttribute('data-target-tour'))){
      goTo('Settlement!E5');
      agentWorkbench('changes',{encore:true,targetTour:intro.hasAttribute('data-target-tour')});
    }else if(book.name==='Marquee'&&intro?.hasAttribute('data-sources-tour')&&workbookSnapshots.has(book)){
      checkImportedResults();
      goTo('Settlement!E5');
      agentWorkbench('sources',{marquee:true});
    }else if(book.name==='Penny'&&intro?.hasAttribute('data-precision-tour')&&tableByName('Charges')){
      goTo('Tickets!D5');calculationPanel(true);
    }else if(book.name==='Penny'&&intro?.hasAttribute('data-rounding-tour')&&tableByName('Charges')){
      goTo('Tickets!E9:E11');
      agentWorkbench('rounding',{rounding:{table:'Charges',field:'Fee',range:'E9:E11',target:'H5',places:'2',basis:'both'}});
    }
  }
  window.addEventListener('storage',e=>{
    if(e.key===headKey(book._id)&&e.newValue&&e.newValue!==storageState.heads.get(book._id)){
      markSaved('Newer copy in another tab',true);
    }
  });
}
async function createVersion(label){
  const item=storageState.latest;
  if(!item||item.id!==docId())throw Error('Save this workbook first.');
  await storageState.pending;
  const db=await localDB(),tx=db.transaction('versions','readwrite');
  archive(tx.objectStore('versions'),item,label);
  await finished(tx);
}
function versionPrompt(){
  const input=textInput('Version name','Revision '+new Date().toLocaleDateString());
  const p=panel('Save a version','Save',async()=>{
    if(!input.value.trim())throw Error('Enter a name.');
    await createVersion(input.value.trim());notice('Version saved on this device.');
  });
  p.content.append(input,element('small','','Named versions are kept until you remove them.'));
  p.open(input);
}
async function restoreVersion(item){
  const id=docId();
  if(id!==item.id)throw Error('This version belongs to another workbook.');
  const next=validateWorkbook(decodeBook(JSON.parse(item.data)));
  next._id=id;
  await createVersion('Before restoring '+item.label);
  change(()=>{book=next;a=initialGridPoint(current());b={...a};view.scrollTo(0,0)});
  notice('Restored '+item.label+'. The previous version is in history.');
}
function duplicateWorkbook(){
  ask('Save a copy',book.name+' copy',name=>{
    const copy=structuredClone(book);copy.name=name;loadBook(copy);
  },'This creates a separate workbook on this device.','Create copy');
}
async function libraryEntries(versions,id=docId()){
  await storageState.pending;
  const db=await localDB();
  const req=versions?db.transaction('versions').objectStore('versions').index('book').getAll(id):db.transaction('summary').objectStore('summary').getAll();
  return (await requestResult(req)).sort((a,b)=>b.at-a.at);
}
async function removeLibraryItem(item,versions){
  const db=await localDB();
  if(!versions&&docId()===item.id)throw Error('Open a different workbook before removing this one.');
  const tx=db.transaction(versions?['versions']:['versions','summary','books'],'readwrite');
  const store=tx.objectStore('versions');
  if(versions)store.delete(item.key);
  else{
    const req=store.index('book').getAllKeys(item.id);
    req.onsuccess=()=>{for(const key of req.result)store.delete(key)};
    tx.objectStore('books').delete(item.id);
    tx.objectStore('summary').delete(item.id);
  }
  await finished(tx);
  if(!versions)try{localStorage.removeItem(headKey(item.id))}catch{}
}
function localLibrary(versions){
  const p=panel(versions?'Version history':'Local workbooks',null);
  const list=element('div','book-list'),search=textInput(versions?'Find a version':'Find a workbook');
  p.dialog.classList.add('library-dialog');
  p.content.append(element('p','',versions?book.name+' · Latest 10 automatic versions and all named versions.':'Saved in this browser on this device. Download a .khartoum backup before clearing site data.'),search,list);
  p.footer.lastChild.textContent='Close';
  p.footer.prepend(action(versions?'Save a version…':'Make a copy…',()=>{
    p.dialog.close();if(versions)versionPrompt();else duplicateWorkbook();
  },'outline',versions?'FileClock':'Copy'));
  if(versions)p.footer.prepend(action('Show changes…',()=>{p.dialog.close();showChanges()},'outline','History'));
  if(!versions)p.footer.prepend(action('Versions',()=>{p.dialog.close();localLibrary(true)},'','History'));
  p.open(search);
  let items;
  const fail=e=>{p.message.textContent=e.message||'Local library unavailable. Download a backup to keep your edits.'};
  function draw(){
    list.replaceChildren();
    const needle=search.value.trim().toLowerCase();
    for(const item of items||[]){
      const title=versions?item.label:item.name;
      if(!title.toLowerCase().includes(needle))continue;
      const active=!versions&&item.id===docId();
      const row=element('div','library-row'),body=element('div','library-body');
      const label=element('b','',title);
      const when=new Date(item.at).toLocaleString(undefined,{dateStyle:'medium',timeStyle:'short'});
      body.append(label,element('small','',when+(versions?'':' · '+item.sheets+' sheet'+(item.sheets===1?'':'s'))));
      const open=action(active?'Current':versions?'Restore':'Open',async btn=>{
        btn.disabled=true;
        try{
          if(versions)await restoreVersion(item);
          else restoreRecord(await savedDocument(item.id));
          p.dialog.close();
        }catch(e){fail(e);btn.disabled=false}
      },'outline');
      open.disabled=active;
      const downloadCopy=button('Download backup','Download',async()=>{
        try{
          const record=versions?item:await savedDocument(item.id);
          download(title+'.khartoum',record.data,'application/json');
        }catch(e){fail(e)}
      });
      downloadCopy.type='button';
      const remove=button('Remove from this device','Trash2',()=>{
        const confirm=panel(versions?'Remove version?':'Remove local workbook?','Remove',async()=>{
          await removeLibraryItem(item,versions);
          items=items.filter(other=>other!==item);draw();
        });
        confirm.content.append(element('p','',title+(versions?' will be removed.':' and all its saved versions will be removed from this device. Download a backup first if you need to keep them.')));
        confirm.open();
      });
      remove.type='button';remove.disabled=active;
      row.append(body);
      if(!active){
        const compare=button("Compare "+title,"ArrowLeftRight",async btn=>{
          btn.disabled=true;
          try{
            const record=versions?item:await savedDocument(item.id);
            if(p.dialog.open)compareCells(comparisonBook(title,JSON.parse(record.data)),null,p.dialog);
          }catch(e){fail(e)}
          finally{btn.disabled=false}
        });
        compare.type="button";row.append(compare);
      }
      row.append(downloadCopy,remove,open);list.append(row);
    }
    if(!list.childElementCount)list.append(element('p','','No '+(versions?'versions':'workbooks')+' found.'));
  }
  search.oninput=draw;
  libraryEntries(versions).then(result=>{items=result;draw()}).catch(fail);
}
function validateSheetMetadata(s){
  validateSplit(s);
  if(s.excelGrid!=null){
    const d=s.excelGrid;
    if(typeof d!=='object'||Array.isArray(d)||d.customHeight!=null&&typeof d.customHeight!=='boolean'||
       ['baseColWidth','defaultColWidth','defaultRowHeight'].some(k=>d[k]!=null&&(!Number.isFinite(d[k])||d[k]<=0))||
       d.baseColWidth!=null&&!Number.isInteger(d.baseColWidth))throw Error('Invalid Excel sheet defaults.');
  }
  for(const o of [s,...(s.tables||[])]){validateSortState(o.sortState);validateSortState(o.filterSort)}
  if(s.query)validQuery(s.query);
  if(s.consolidation)validConsolidation(s.consolidation);
  function checkRange(range){
    if(!Array.isArray(range)||range.length!==4)throw Error('Invalid worksheet range.');
    safeArea(...range,Number.MAX_SAFE_INTEGER);
  }
  function validAddress(addr){
    const [x,y]=position(addr);if(x>=maxCols||y>=maxRows)throw Error('Invalid address '+addr);
  }
  for(const [key,max] of [['hiddenRows',maxRows],['hiddenCols',maxCols],['savedFilterRows',maxRows]]){
    if(s[key]&&(!Array.isArray(s[key])||s[key].some(i=>!Number.isInteger(i)||i<0||i>=max)))throw Error('Invalid hidden coordinates.');
  }
  for(const [key,max] of [['widths',maxCols],['heights',maxRows]]){
    for(const [i,size] of Object.entries(s[key]||{})){
      if(!Number.isInteger(+i)||+i<0||+i>=max||!Number.isFinite(size)||size<=0||size>5000)throw Error('Invalid worksheet dimensions.');
    }
  }
  for(const key of ['freezeRows','freezeCols']){
    if(s[key]!=null&&(!Number.isInteger(s[key])||s[key]<0||s[key]>(key==='freezeRows'?maxRows:maxCols)))throw Error('Invalid frozen panes.');
  }
  if(s.tabColor&&!/^#[\da-f]{6}$/i.test(s.tabColor))throw Error('Invalid tab color.');
  for(const key of ['filters','merges','validations','rules','plots'])if(s[key]&&!Array.isArray(s[key]))throw Error('Invalid '+key);
  for(const range of s.merges||[])checkRange(range);
  for(const rule of s.rules||[]){
    checkRange(rule.range);
    if(rule.also!=null){if(!Array.isArray(rule.also))throw Error('Invalid formatting range list.');for(const area of rule.also)checkRange(area)}
    if(!rule.rule||typeof rule.rule.type!=='string')throw Error('Invalid conditional formatting.');
  }
  for(const item of s.validations||[]){
    checkRange(item.range);
    if(!validationKinds.some(([k])=>k===item.kind))throw Error('Invalid data validation.');
    if(item.kind==='list'&&(!Array.isArray(item.options)||item.options.some(v=>typeof v!=='string')))throw Error('Invalid list options.');
    if(item.kind==='range'&&typeof item.source!=='string')throw Error('Invalid source range.');
    if(item.kind==='custom'&&typeof item.predicate!=='string')throw Error('Invalid validation formula.');
    for(const key of ['firstFormula','secondFormula','message','errorTitle','prompt','promptTitle'])
      if(item[key]!=null&&typeof item[key]!=='string')throw Error('Invalid validation settings.');
    if(item.alert!=null&&!['stop','warning','information','off'].includes(item.alert))throw Error('Invalid validation alert.');
  }
  if(s.pivot){
    checkRange(s.pivot.range);
    safeArea(0,0,s.pivot.width-1,s.pivot.height-1);
  }
  validatePivotMetadata(s);
  if(s.advanced)validateAdvanced(s);
  for(const f of columnFilters(s)){
    if(!Number.isInteger(f.x)||f.x<0||f.x>=maxCols||f.include&&!Array.isArray(f.include))throw Error('Invalid column filter.');
  }
  if(s.autoFilter)checkRange(s.autoFilter);
  for(const [addr,note] of Object.entries(s.notes||{})){
    validAddress(addr);if(typeof note!=='string')throw Error('Invalid cell note.');
  }
  for(const [addr,link] of Object.entries(s.links||{})){
    validAddress(addr);if(!linkAllowed(link))throw Error('Invalid cell link.');
  }
  for(const formats of [s.styles,s.rowStyles,s.columnStyles])for(const st of Object.values(formats||{}))validateCellFormat(st);
}
function validateCellFormat(st){
    if(!st||typeof st!=='object'||Array.isArray(st))throw Error('Invalid style.');
    if(st.size&&(!Number.isFinite(+st.size)||+st.size<1||+st.size>500))throw Error('Invalid font size.');
    if(st.font&&(typeof st.font!=='string'||st.font.length>128))throw Error('Invalid font.');
    if(st.numFmt&&(typeof st.numFmt!=='string'||st.numFmt.length>512))throw Error('Invalid number format.');
    if(st.rotation!=null&&(!Number.isInteger(st.rotation)||st.rotation!==255&&Math.abs(st.rotation)>90))throw Error('Invalid text orientation.');
    if(st.indent!=null&&(!Number.isInteger(st.indent)||st.indent<0||st.indent>255))throw Error('Invalid indent.');
    if(st.direction&&!['rtl','ltr'].includes(st.direction))throw Error('Invalid text direction.');
    if(st.fillPattern&&!fillPatterns.some(([key])=>key===st.fillPattern))throw Error('Invalid fill pattern.');
    if(st.bar)delete st.bar;
    if(st.glyph)delete st.glyph;
    if(st.styleName!=null&&(typeof st.styleName!=='string'||!st.styleName.trim()||st.styleName.length>255))throw Error('Invalid cell style name.');
    if(st.styleOverrides!=null&&(!Array.isArray(st.styleOverrides)||st.styleOverrides.length>6||
      !st.styleOverrides.every(v=>cellStyleKeys.includes(v))))throw Error('Invalid cell style override.');
}
