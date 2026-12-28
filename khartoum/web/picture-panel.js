"use strict";
const pictureAccept='image/png,image/jpeg,image/gif,image/bmp,image/webp,image/x-icon';
async function decodePicture(item){
  const img=new Image();
  img.src=pictureURL(item);
  try{await img.decode()}catch{throw Error('This file is not a readable picture.')}
  const {naturalWidth:width,naturalHeight:height}=img;
  if(!width||!height||width*height>36000000)throw Error('Use a picture up to 36 megapixels.');
  return {...item,width,height};
}
async function localPicture(file){
  if(file.size>pictureFileLimit)throw Error('Choose a picture up to 8 MiB.');
  return decodePicture(newPictureAsset(new Uint8Array(await file.arrayBuffer())));
}
async function fetchPicture(source,signal){
  const url=pictureSource(source);
  // Only this button-initiated action can make an external request. Never
  // follow redirects, send cookies, or submit the workbook as a referrer.
  const r=await fetch(url.href,{credentials:'omit',redirect:'error',referrerPolicy:'no-referrer',signal});
  if(!r.ok||!r.body)throw Error('The picture source returned HTTP '+r.status+'.');
  const reader=r.body.getReader(),chunks=[];
  let size=0;
  try{
    while(true){
      const {value,done}=await reader.read();if(done)break;
      size+=value.length;
      if(size>pictureFileLimit)throw Error('The web picture exceeds 8 MiB.');
      chunks.push(value);
    }
  }finally{await reader.cancel().catch(()=>{})}
  const bytes=new Uint8Array(size);let at=0;
  for(const chunk of chunks){bytes.set(chunk,at);at+=chunk.length}
  return decodePicture(newPictureAsset(bytes));
}
function pictureSources(){
  const p=panel('Workbook pictures',''),target=book;
  p.dialog.classList.add('picture-sources');
  const list=element('div','picture-source-list');
  const offline=document.querySelector('meta[name="kh-network"]')?.content==='offline';
  const note=element('p','',offline?'Web requests are off for this site. Use a local file to supply a picture, or open a portable workbook to load it yourself.':'Opening a workbook never contacts a picture source. Loading sends a request to the displayed address and saves a copy in this workbook.');
  p.content.append(note,list);
  const controller=new AbortController();
  p.dialog.addEventListener('close',()=>controller.abort());
  function redraw(){
    const loaded=new Map(book.imageSources?.map(v=>[v.source,v.key])||[]);
    const failed=pictureFailures.get(book)||new Set();
    const urls=[...new Set([...model.imageRequests,...failed,...loaded.keys()])];
    list.replaceChildren();
    if(!urls.length)list.append(element('small','','No web pictures. Use =IMAGE(A1) to reference an HTTPS address.'));
    let shown=0;
    const page=()=>{
      for(const source of urls.slice(shown,shown+30)){
        const key=loaded.get(source),item=assetByKey(key);
        const box=element('div','picture-connection'),status=element('b','',item?'Saved offline':failed.has(source)?'Unavailable':'Blocked');
        const addr=element('span','picture-address',source);
        const pic=element('img','picture-thumbnail');
        if(item){pic.src=pictureURL(item);pic.alt='Saved picture'}
        else pic.hidden=true;
        const input=element('input');input.type='file';input.accept=pictureAccept;input.hidden=true;
        async function load(file){
          p.message.textContent='';
          if(target!==book)return;
          box.inert=true;status.textContent='Loading…';
          try{
            const next=file?await localPicture(file):await fetchPicture(source,AbortSignal.any([controller.signal,AbortSignal.timeout(20000)]));
            if(!p.dialog.open||target!==book)return;
            change(()=>{
              failed.delete(source);
              const key=registerPicture(book,next);
              book.imageSources=[...(book.imageSources||[]).filter(v=>v.source!==source),{source,key}];
            });
          }catch(err){
            if(!p.dialog.open||target!==book)return;
            if(!key&&!file)change(()=>{failed.add(source);pictureFailures.set(book,failed)});
            p.message.textContent=file?err.message:'Could not load that address. Check the link and browser permissions, or use a local file.';
          }finally{redraw()}
        }
        input.onchange=()=>{if(input.files.length)load(input.files[0])};
        const net=action(item?'Refresh':'Load picture',()=>load(),'outline');
        try{pictureSource(source)}catch{net.disabled=true}
        if(offline)net.hidden=true;
        const controls=group(net,action('Use local file',()=>input.click()),input);
        if(item)controls.append(action('Forget',()=>{
          change(()=>{book.imageSources=book.imageSources.filter(v=>v.source!==source)});redraw();
        }));
        box.append(group(pic,status),addr,controls);list.append(box);
      }
      shown+=30;
      if(shown<urls.length){
        const next=action('Show more',()=>{next.remove();page()});list.append(next);
      }
    };
    page();
  }
  redraw();p.open();
}
function putPicture(x,y,key,alt,fit=false){
  const s=current(),state=model.getCellArrayStructure(book.index,y+1,x+1);
  if(state.DynamicChild||state.ArrayChild)throw Error('Choose a cell outside the spill range.');
  set(x,y,excelLiteral(alt||'Picture'));setCellPicture(x,y,key);
  if(fit){
    (s.heights??={})[y]=Math.max(s.heights[y]||0,88);
    (s.widths??={})[x]=Math.max(s.widths[x]||gridState.x.size(x),110);
  }
}
async function pastePicture(file){
  const s=current(),{x,y}=a;
  try{
    const data=await localPicture(file);
    if(current()===s)change(()=>putPicture(x,y,registerPicture(book,data),file.name.replace(/\.[^.]*$/,'')||'Picture',true));
  }catch(err){notice(err.message)}
}

function picturePanel(index=-1){
  const tab=current(),drawing=tab.drawings?.[index],x=drawing?.x??a.x,y=drawing?.y??a.y,id=ref(x,y);
  const cellKey=!drawing&&tab.pictures?.[id],original=assetByKey(drawing?.key||cellKey),editing=!!original;
  const p=panel(editing?'Edit picture':'Insert picture',editing?'Update':'Insert',save);
  p.dialog.classList.add('picture-panel');
  const destination=textInput('Anchor cell',id);
  const mode=selectInput('Placement',[['cell','In cell'],['over','Over cells']],drawing?'over':'cell');
  const alt=textInput('Alt text',drawing?.alt??(cellKey?valueAt(x,y):''));
  alt.maxLength=1024;
  const hyperlink=drawingLinkEditor(drawing?.hyperlink);
  const width=textInput('Picture width',drawing?.width||'240'),height=textInput('Picture height',drawing?.height||'160');
  const lock=checkBox('Lock aspect ratio',drawing?.lock!==false),fit=checkBox('Enlarge cell to fit',!cellKey);
  const replace=checkBox('Replace existing contents');
  const size=group(labelled('Width (px)',[width]),labelled('Height (px)',[height]),lock.row);
  const file=element('input');file.type='file';file.accept=pictureAccept;
  file.setAttribute('aria-label','Picture file');
  const preview=element('div','picture-preview'),hint=element('small','','PNG, JPEG, GIF, BMP, WebP or ICO. Up to 8 MiB per picture.');
  let item=original,ratio=drawing?drawing.width/drawing.height:1;
  function show(){
    preview.replaceChildren();
    if(item){
      const img=element('img');img.src=pictureURL(item);img.alt=alt.value;preview.append(img);
    }else preview.append(element('small','','Choose a picture from this device'));
    p.ok.disabled=!item;
  }
  function update(){
    const inCell=mode.value==='cell';
    size.hidden=inCell;fit.row.hidden=!inCell;hyperlink.pane.hidden=inCell;
    let occupied=false;
    try{
      const [i,j]=rangeOf(destination.value);
      occupied=!!raw(i,j)&&!(cellKey&&i===x&&j===y);
    }catch{}
    replace.row.hidden=!inCell||!occupied;
    replace.el.checked=false;
  }
  width.oninput=()=>{if(lock.el.checked)height.value=Math.round(Number(width.value)/ratio)||''};
  height.oninput=()=>{if(lock.el.checked)width.value=Math.round(Number(height.value)*ratio)||''};
  lock.el.onchange=()=>{if(+height.value>0&&+width.value>0)ratio=+width.value/+height.value};
  file.onchange=async()=>{
    const selected=file.files[0];if(!selected)return;
    p.ok.disabled=true;p.message.textContent='';
    try{
      const data=await localPicture(selected);
      if(file.files[0]!==selected)return;
      item=data;ratio=item.width/item.height;
      const scale=Math.min(1,450/item.width,320/item.height);
      width.value=Math.max(1,Math.round(item.width*scale));
      height.value=Math.max(1,Math.round(item.height*scale));
      if(!alt.value)alt.value=selected.name.replace(/\.[^.]*$/,'');
      show();
    }catch(err){p.message.textContent=err.message;item=null;show()}
  };
  mode.onchange=destination.oninput=update;
  function save(){
    if(tab!==current()||!item)throw Error('Select a picture first.');
    const [i,j,r,d]=rangeOf(destination.value);
    if(i!==r||j!==d)throw Error('Choose a single destination cell.');
    const inCell=mode.value==='cell';
    if(inCell&&!replace.row.hidden&&!replace.el.checked)throw Error('Choose an empty cell or select Replace existing contents.');
    change(()=>{
      const key=registerPicture(book,item);
      const label=alt.value.trim()||'Picture';
      if(cellKey&&(i!==x||j!==y||!inCell))set(x,y,'');
      if(inCell){
        if(drawing)tab.drawings.splice(index,1);
        putPicture(i,j,key,label,fit.el.checked);
      }else{
        const changes={...drawing,x:i,y:j,key,alt:label,width:+width.value,height:+height.value,lock:lock.el.checked};
        if(!drawing||x!==i||y!==j)Object.assign(changes,{dx:0,dy:0});
        hyperlink.apply(changes);validatePictureDrawing(changes);
        if(drawing)tab.drawings[index]=changes;
        else{
          if(tab.drawings?.length>=512)throw Error('Use at most 512 floating pictures per sheet.');
          (tab.drawings??=[]).push(changes);
        }
      }
    });
    if(inCell)selectRect([i,j,i,j],true);
    else focusPicture(drawing?index:tab.drawings.length-1);
  }
  p.content.append(preview,file,hint,group(labelled('Placement',[mode]),labelled('Anchor cell',[destination])),
    size,fit.row,replace.row,labelled('Alt text',[alt]),hyperlink.pane);
  if(editing)p.footer.prepend(action('Remove',()=>{
    if(drawing)removePicture(index);
    else change(()=>set(x,y,''));
    p.dialog.close();
  }));
  else p.content.append(element('small','','For a web picture, enter =IMAGE(A1) in a cell and review the URL under Data → Workbook pictures.'));
  show();update();p.open(editing?alt:file);
}
