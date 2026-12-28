"use strict";
// The worksheet, a ctrlProp part and a legacy VML shape can all describe
// the same control. Join by shape ID, never by caption or document order.
const officeVML='urn:schemas-microsoft-com:office:office';
const controlName=(kind)=>kind==='CheckBox'?'Checkbox':kind;
function formVMLAnchor(data,s,defaults){
  const numbers=child(data,'Anchor')?.textContent.split(',').map(Number)||[];
  if(numbers.length!==8||!numbers.every(Number.isFinite))throw Error('Missing legacy control position.');
  const [x,dx,y,dy,r,rx,d,dy2]=numbers;
  if(r<x||d<y||r-x>16384||d-y>16384)throw Error('Invalid control position.');
  let width=rx-dx,height=dy2-dy;
  for(let j=x;j<r;j++)width+=s.widths?.[j]||defaults.w;
  for(let j=y;j<d;j++)height+=s.heights?.[j]||defaults.h;
  return {x,y,dx,dy,width:Math.max(1,Math.round(width)),height:Math.max(1,Math.round(height))};
}
function readExcelControls(files,xml,rels,s,warnings){
  const objects=new Map(),used=new Set(),groups=[];
  const defaults=excelGridDefaults(s);
  function readLegacy(rel){
    for(const shape of descendants(xmlPart(files,rel.target),'shape')){
      const data=firstTag(shape,'ClientData'),kind=attr(data,'ObjectType');
      if(!kind||kind==='Note'||kind==='Pict')continue;
      const name=attr(shape,'id'),key=shape.getAttributeNS(officeVML,'spid')||name;
      const id=key.replace(/^_x0000_s/,'');
      objects.set(id,{shape,data,name:key!==name?name:'',kind});
    }
  }
  for(const legacy of descendants(xml,'legacyDrawing')){
    const rel=rels.get(relAttr(legacy));
    if(!rel||rel.external||rel.type!=='vmlDrawing')continue;
    try{readLegacy(rel)}catch{warnings.add('unreadable legacy drawing')}
  }
  for(const entry of descendants(xml,'control')){
    const id=attr(entry,'shapeId'),rel=rels.get(relAttr(entry));
    if(!id||!rel||rel.external||rel.type!=='ctrlProp'){
      if(id&&!objects.get(id)?.entry)warnings.add('controls and embedded objects');
      continue;
    }
    try{
      const part=xmlPart(files,rel.target).documentElement;
      if(part.localName!=='formControlPr'||part.namespaceURI!==nsExcel14)throw Error();
      const prior=objects.get(id);
      objects.set(id,{...prior,part,entry,kind:attr(part,'objectType'),name:attr(entry,'name')||prior?.name});
    }catch{warnings.add('unsupported form controls')}
  }
  let active='';
  for(const [id,{part,entry,shape,data,kind:rawKind,name}] of objects){
    used.add(id);
    if((s.controls?.length||0)>=1024){warnings.add('extra form controls');continue}
    try{
      const kind=rawKind==='Checkbox'?'CheckBox':rawKind;
      if(!formKind(kind))throw Error('Unknown control.');
      const control=child(entry,'controlPr'),anchor=child(control,'anchor');
      const at=anchor?readDrawingAnchor(anchor,s,null,defaults):formVMLAnchor(data,s,defaults);
      validateObjectAnchor(at);
      const vml=k=>child(data,k)?.textContent?.trim()||'';
      const read=(k,key)=>attr(part,k)||vml(key||k[0].toUpperCase()+k.slice(1));
      const integer=(key,fallback)=>{const n=read(key);return /^\d+$/.test(n)?Math.min(65535,+n):fallback};
      const box=firstTag(shape,'textbox');
      // Take the text only, discarding all VML, paths and event attributes.
      const caption=(box?.textContent||'').trim().replace(/\s+/g,' ').slice(0,8192);
      const p={...at,kind,caption,name:uniqueControlName(s,name||formKind(kind)+' '+id),value:0};
      if(child(data,'FmlaMacro')||attr(control,'macro'))warnings.add('control macro assignments omitted');
      if(attr(control,'print')==='0'||/^false$/i.test(vml('PrintObject')))p.print=false;
      if(!formPassive(kind)&&kind!=='Button'){
        const link=read('fmlaLink');
        if(link)p.link=link.slice(0,8192).replace(/^=/,'');
      }
      if(formToggle(kind)){
        const value=read('checked');
        p.value=/^(Checked|1)$/i.test(value)?1:/^(Mixed|2)$/i.test(value)&&kind==='CheckBox'?2:0;
      }
      if(kind==='GBox')groups.push(p);
      if(kind==='Radio'){
        const first=flag(part,'firstButton')||!!child(data,'FirstButton');
        if(first||!active){
          const parent=groups.slice().reverse().find(g=>p.x>=g.x&&p.y>=g.y&&
            inRect(p.x,p.y,[g.x,g.y,...pictureExtent(s,g)]));
          active=parent?.name||'Options '+id;
          if(s.controls?.some(q=>q.group===active))active='Options '+id;
        }
        p.group=active;
      }
      if(formStepper(kind)){
        p.min=integer('min',0);p.max=integer('max',100);
        if(p.max<=p.min)throw Error('Invalid bounds');
        p.step=integer('inc',1)||1;p.page=integer('page',10)||10;
        p.value=Math.min(p.max,Math.max(p.min,integer('val',0)));
        p.horizontal=flag(part,'horiz')||!!child(data,'Horiz');
      }
      if(formPicker(kind)){
        p.items=read('fmlaRange').slice(0,8192).replace(/^=/,'');
        p.value=integer('sel',0);p.lines=Math.min(255,integer('dropLines',8)||8);
        if(!p.items||!['','single'].includes(read('seltype','SelType').toLowerCase()))
          warnings.add('some list settings converted to single selection');
      }
      (s.controls??=[]).push(p);
    }catch{warnings.add('unsupported form controls')}
  }
  const links=new Map();
  for(const p of s.controls||[])if(p.kind==='Radio'&&p.link)links.set(p.group,p.link);
  for(const p of s.controls||[])if(p.kind==='Radio'&&links.has(p.group))p.link=links.get(p.group);
  return used;
}
