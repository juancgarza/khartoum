"use strict";
// Keep files in a draft until the parent Page setup dialog commits. Closing
// either dialog must not grow the document's shared picture library.
function pagePictureEditor(images,variant,header,footer,initial,refresh){
  const locations=[['LH','Left header'],['CH','Center header'],['RH','Right header'],
    ['LF','Left footer'],['CF','Center footer'],['RF','Right footer']];
  const slot=selectInput('Picture position',locations,initial);
  const caption=variant==='first'?'First page':variant==='even'?'Even pages':'Default';
  const ui=panel('Header and footer pictures','Use picture',save);
  ui.dialog.classList.add('picture-panel','page-picture-panel');
  const file=element('input');file.type='file';file.accept=pictureAccept;
  file.setAttribute('aria-label','Header or footer picture');
  const preview=element('div','picture-preview');
  const alt=textInput('Picture description');alt.maxLength=1024;
  const width=textInput('Printed width','','number'),height=textInput('Printed height','','number');
  for(const el of [width,height]){el.min=.01;el.max=16384;el.step='any'}
  const lock=checkBox('Lock aspect ratio',true);
  const target=()=>slot.value[1]==='H'?header:footer;
  const key=()=>pageImageId(variant+(target()===header?'Header':'Footer'),slot.value[0]);
  const remove=action('Remove picture',()=>{
    const field=target();
    const tokens=pageImageCodes(field.value).filter(c=>c.section===slot.value[0]).reverse();
    for(const token of tokens)field.setRangeText('',token.start,token.start+2);
    delete images[key()];refresh();ui.dialog.close();
  },'remove-object','Trash2');
  ui.footer.prepend(remove);
  let draft,scale=1,pending=0;
  function show(){
    preview.replaceChildren();
    const item=draft&&(draft.item||assetByKey(draft.key));
    ui.ok.disabled=!item;
    remove.hidden=!images[key()];
    if(item){
      const img=element('img');img.src=pictureURL(item);img.alt=draft.alt;
      preview.append(img);
    }else preview.append(element('small','','Choose a logo or watermark'));
    width.value=draft?.width??'';height.value=draft?.height??'';alt.value=draft?.alt||'';
    scale=draft?draft.width/draft.height:1;
  }
  function selectSlot(){
    pending++;file.value='';draft=images[key()];
    ui.message.textContent='';show();
  }
  slot.onchange=selectSlot;
  file.onchange=async()=>{
    const source=file.files[0];if(!source)return;
    const request=++pending;
    ui.ok.disabled=true;ui.message.textContent='';
    try{
      const input=await localPicture(source);
      if(request!==pending)return;
      const ratio=Math.min(1,152/input.width,32/input.height);
      draft={item:input,alt:source.name.replace(/\.[^.]*$/,'').slice(0,1024),
        width:Math.max(1,Math.round(input.width*ratio)),height:Math.max(1,Math.round(input.height*ratio))};
    }catch(error){if(request===pending)ui.message.textContent=error.message}
    if(request===pending)show();
  };
  width.oninput=()=>{if(lock.el.checked&&+width.value>0)height.value=Math.max(.01,+width.value/scale).toFixed(2)};
  height.oninput=()=>{if(lock.el.checked&&+height.value>0)width.value=Math.max(.01,+height.value*scale).toFixed(2)};
  lock.el.onchange=()=>{if(+height.value>0&&+width.value>0)scale=+width.value/+height.value};
  function save(){
    const next={...draft,alt:alt.value,width:+width.value,height:+height.value};
    if(!draft||!validPageImage(next))throw Error('Choose a picture and its print size.');
    const field=target(),part=slot.value[0];
    if(!pageImageCodes(field.value).some(c=>c.section===part)){
      if(field.value.length>251)throw Error('Shorten the header or footer to make room for a picture.');
      field.value+='&'+part+'&G';
    }
    images[key()]=next;refresh();
  }
  ui.content.append(labelled(caption,[slot]),preview,file,
    group(labelled('Width (px)',[width]),labelled('Height (px)',[height]),lock.row),
    labelled('Alternative text',[alt]),element('small','','For a larger logo, adjust the margins under Layout. Oversize pictures extend into the printed sheet.'));
  selectSlot();ui.open(slot);
}
function savePagePictures(page,images){
  for(const id of pageImageIds(page.headers)){
    const v=images[id];if(!v)continue;
    const key=v.item?registerPicture(book,v.item):v.key;
    (page.images??={})[id]={key,width:v.width,height:v.height,alt:v.alt};
  }
}
