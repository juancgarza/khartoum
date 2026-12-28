"use strict";
// A cell's vm index points into valueMetadata. A metadata block references
// futureMetadata, which references a rich value. The rich value's structure
// determines the order of its fields. No index is a media file number.
function readPictureParts(files,rels,warnings){
  const target={},known=new Map(),used=new Set(),values=new Map(),sources=new Map();
  function read(rel){
    if(!rel||rel.type!=='image'||rel.external||!files[rel.target])return;
    const path=rel.target;
    if(!known.has(path)){
      try{known.set(path,registerPicture(target,newPictureAsset(files[path])));used.add(path)}
      catch{known.set(path,null);warnings.add('unsupported or oversized pictures')}
    }
    return known.get(path);
  }
  const paths=new Map([...rels.values()].filter(r=>!r.external).map(rel=>[rel.type.toLowerCase(),rel.target]));
  const path=(type,fallback)=>paths.get(type.toLowerCase())||fallback;
  const part=(type,fallback)=>xmlPart(files,path(type,fallback),false);
  const metadata=part('sheetMetadata','xl/metadata.xml');
  const errors=new Map();
  function readValues(){
    if(!metadata||!firstTag(metadata,'valueMetadata'))return;
    const data=part('rdRichValue','xl/richData/rdrichvalue.xml');
    const types=part('rdRichValueStructure','xl/richData/rdrichvaluestructure.xml');
    if(!data||!types)return;
    const localPath=path('richValueRel','xl/richData/richValueRel.xml');
    const localRels=relationships(files,localPath);
    const local=descendants(xmlPart(files,localPath,false),'rel').map(node=>localRels.get(relAttr(node)));
    const webPath=path('rdRichValueWebImage','xl/richData/rdRichValueWebImage.xml');
    const webRels=relationships(files,webPath);
    const web=descendants(xmlPart(files,webPath,false),'webImageSrd').map(item=>{
      const link=name=>webRels.get(relAttr(child(item,name)));
      const addr=link('address'),rel=link('blip');
      let source;
      if(addr?.external&&addr.type==='hyperlink'){
        try{pictureSource(addr.target);source=addr.target}catch{}
      }
      return {rel,source};
    });
    const structures=childrenNamed(types.documentElement,'s').map(node=>({
      type:attr(node,'t').toLowerCase(),keys:childrenNamed(node,'k').map(k=>attr(k,'n'))
    }));
    const records=childrenNamed(data.documentElement,'rv').map(v=>{
      const st=structures[+attr(v,'s')];
      if(!st)return;
      const parts=childrenNamed(v,'v'),get=k=>parts[st.keys.indexOf(k)]?.textContent;
      if(st.type==='_error'){
        const id=+get('errorType');
        const error=id===17?'#BUSY!':richErrorNames[id];
        return error?{error}:undefined;
      }
      if(!['_localimage','_webimage'].includes(st.type))return;
      const alt=readExcelString(get('Text')||'Picture');
      const src=st.type==='_localimage'?{rel:local[+get('_rvRel:LocalImageIdentifier')]}:web[+get('WebImageIdentifier')];
      const key=read(src?.rel);
      if(src?.source&&key)sources.set(src.source,key);
      if(key)return {key,alt};
    });
    const all=childrenNamed(firstTag(metadata,'metadataTypes'),'metadataType');
    const typeId=all.findIndex(n=>attr(n,'name')==='XLRICHVALUE')+1;
    const future=descendants(metadata,'futureMetadata').find(n=>attr(n,'name')==='XLRICHVALUE');
    if(!typeId||!future)return;
    const info=childrenNamed(future,'bk').map(b=>firstTag(b,'rvb'));
    for(const [i,b] of childrenNamed(firstTag(metadata,'valueMetadata'),'bk').entries()){
      const rc=childrenNamed(b,'rc').find(r=>+attr(r,'t')===typeId);
      const item=rc&&info[+attr(rc,'v')];
      const record=item&&records[+attr(item,'i')];
      if(record?.error)errors.set(i+1,record.error);
      else if(record)values.set(i+1,record);
    }
  }
  try{readValues()}catch{warnings.add('some in-cell pictures')}
  function attach(next){
    if(target.media?.length)next.media=target.media;
    if(sources.size)next.imageSources=[...sources].map(([source,key])=>({source,key}));
    if(Object.keys(files).some(n=>/^xl\/media\/[^/]+$/i.test(n)&&!used.has(n)))warnings.add('some media');
  }
  function chartImage(rel){
    if(!rel?.external&&rel?.type==='image')used.add(rel.target);
  }
  return {read,values,errors,attach,chartImage};
}

function readDrawingAnchor(anchor,s,xfrm,defaults=excelGridDefaults(s)){
  const from=child(anchor,'from'),to=child(anchor,'to'),pos=child(anchor,'pos');
  const ext=child(anchor,'ext')||child(xfrm,'ext');
  const coord=(part,k)=>Number(child(part,k)?.textContent||0);
  function axis(name,px,sizes,base,limit){
    let start=coord(from,name),offset=Math.round((from?coord(from,name+'Off'):+attr(pos,px))/emu);
    if(!from)while(start<limit-1&&offset>=(sizes?.[start]||base)){offset-=sizes?.[start]||base;start++}
    const side=px==='x'?'cx':'cy';
    let size=+attr(ext,side)/emu;
    if(!(size>0)){
      const end=coord(to,name);
      if(end-start>16384||end<start)throw Error('Invalid picture extent.');
      size=coord(to,name+'Off')/emu-offset;
      for(let j=start;j<end;j++)size+=sizes?.[j]||base;
    }
    return [start,offset,Math.max(1,Math.round(size))];
  }
  const [x,dx,width]=axis('col','x',s.widths,defaults?.w||64,maxCols),[y,dy,height]=axis('row','y',s.heights,defaults?.h||20,maxRows);
  return {x,y,dx,dy,width,height};
}
function readPictureDrawing(anchor,pic,rels,s,pictures,warnings){
  if(s.drawings?.length>=512){warnings.add('extra pictures');return}
  const key=pictures.read(rels.get(relAttr(firstTag(pic,'blip'),'embed')));
  if(!key){warnings.add('linked or unsupported pictures');return}
  const xfrm=firstTag(pic,'xfrm');
  const {x,y,dx,dy,width,height}=readDrawingAnchor(anchor,s,xfrm);
  const nv=firstTag(pic,'cNvPr'),client=child(anchor,'clientData');
  const item={key,x,y,dx,dy,width,height,alt:attr(nv,'descr')||attr(nv,'name')||'Picture',
    lock:flag(firstTag(pic,'picLocks'),'noChangeAspect')};
  readDrawingIdentity(item,nv);
  if(client?.hasAttribute('fPrintsWithSheet')&&!flag(client,'fPrintsWithSheet'))item.print=false;
  if(+attr(xfrm,'rot'))item.angle=(+attr(xfrm,'rot')/60000)%360;
  if(flag(xfrm,'flipH'))item.flipX=true;
  if(flag(xfrm,'flipV'))item.flipY=true;
  const src=firstTag(pic,'srcRect');
  if(src&&['l','t','r','b'].some(k=>+attr(src,k)))warnings.add('picture cropping');
  readDrawingLink(item,nv,rels,warnings);
  validatePictureDrawing(item,new Set([key]));
  (s.drawings??=[]).push(item);
}
function drawingOffset(i,sizes,base,delta,units){
  let n=i*base+delta;
  for(const [k,w] of Object.entries(sizes||{}))if(+k<i)n+=w-base;
  return Math.round(n*units);
}
function drawingLocation(ctx,p,units=1){
  const {w,h,widths,heights}=ctx.drawingGrid||{...excelGridDefaults(ctx.s),widths:ctx.s.widths,heights:ctx.s.heights};
  return {x:drawingOffset(p.x,widths,w,p.dx,units),y:drawingOffset(p.y,heights,h,p.dy,units)};
}
function writePictureDrawing(ctx,doc,rels,p,id){
  const rId=addRelationship({rels},'image',ctx.pictures.media(p.key));
  const anchor=drawNode(doc.documentElement,'xdr:oneCellAnchor');
  const from=drawNode(anchor,'xdr:from');
  for(const [name,value] of Object.entries({col:p.x,colOff:p.dx*emu,row:p.y,rowOff:p.dy*emu}))
    drawNode(from,'xdr:'+name,{},value);
  const size={cx:p.width*emu,cy:p.height*emu};
  drawNode(anchor,'xdr:ext',size);
  const pic=drawNode(anchor,'xdr:pic'),nv=drawNode(pic,'xdr:nvPicPr');
  writeDrawingLink(p,drawNode(nv,'xdr:cNvPr',{...drawingIdentity(p,id,'Picture'),descr:p.alt}),rels);
  const props=drawNode(nv,'xdr:cNvPicPr');
  if(p.lock)drawNode(props,'a:picLocks',{noChangeAspect:1});
  const fill=drawNode(pic,'xdr:blipFill');
  drawNode(fill,'a:blip',{'r:embed':rId});
  drawNode(drawNode(fill,'a:stretch'),'a:fillRect');
  const shape=drawNode(pic,'xdr:spPr');
  const transform=drawNode(shape,'a:xfrm',{rot:p.angle?Math.round(p.angle*60000):null,flipH:p.flipX?1:null,flipV:p.flipY?1:null});
  drawNode(transform,'a:off',drawingLocation(ctx,p,emu));
  drawNode(transform,'a:ext',size);
  drawNode(drawNode(shape,'a:prstGeom',{prst:'rect'}),'a:avLst');
  drawNode(anchor,'xdr:clientData',{fPrintsWithSheet:p.print===false?0:null});
}
