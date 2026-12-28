"use strict";
// VML header pictures use LH, CH, RH, LF, CF, RF, plus EVEN or FIRST.
// Only resolve raster parts already inside the package. Neither arbitrary
// VML shape markup nor CSS from a workbook reaches the page.
function pageImageId(field,section){
  return section+(field.endsWith('Header')?'H':'F')+(field.startsWith('odd')?'':field.startsWith('first')?'FIRST':'EVEN');
}
function pageImageCodes(text){
  const codes=[];let section='C';
  for(const m of text.matchAll(/&&|&"[^"]*"|&([LRCG])/gi)){
    if(!m[1])continue;
    const k=m[1].toUpperCase();
    if(k==='G')codes.push({section,start:m.index});else section=k;
  }
  return codes;
}
function pageImageIds(headers){
  const ids=new Set();
  for(const field of pageFields)for(const {section} of pageImageCodes(headers?.[field]||''))ids.add(pageImageId(field,section));
  return ids;
}
function validPageImage(v){
  return !!v&&[v.width,v.height].every(n=>Number.isFinite(n)&&n>0&&n<=16384)&&
    typeof v.alt==='string'&&v.alt.length<=1024;
}
function readPageImages(files,xml,rels,s,pictures,warnings){
  const ids=pageImageIds(s.page?.headers);
  if(!ids.size)return;
  try{
    const legacy=rels.get(relAttr(firstTag(xml,'legacyDrawingHF')));
    if(legacy?.type==='vmlDrawing'&&!legacy.external){
      const doc=xmlPart(files,legacy.target),media=relationships(files,legacy.target);
      for(const shape of descendants(doc,'shape')){
        const id=attr(shape,'id').toUpperCase();
        if(!ids.has(id))continue;
        const data=child(shape,'imagedata'),rel=data?.getAttributeNS(officeVML,'relid')||relAttr(data);
        const style=attr(shape,'style');
        const size=k=>{
          const m=new RegExp('(?:^|;)\\s*'+k+'\\s*:\\s*(\\d*\\.?\\d+)\\s*(pt|px|in|cm|mm)?\\s*(?:;|$)','i').exec(style);
          return m&&Number(m[1])*({pt:4/3,px:1,in:96,cm:96/2.54,mm:96/25.4})[(m[2]||'pt').toLowerCase()];
        };
        const item={width:size('width'),height:size('height'),alt:(data?.getAttributeNS(officeVML,'title')||'').slice(0,1024)};
        if(!validPageImage(item))continue;
        item.key=pictures.read(media.get(rel));
        if(!item.key)continue;
        if(['gain','blacklevel','cropleft','cropright','croptop','cropbottom'].some(k=>attr(data,k)))warnings.add('header or footer picture effects');
        (s.page.images??={})[id]=item;ids.delete(id);
      }
    }
  }catch{warnings.add('invalid header or footer picture data')}
  if(ids.size)warnings.add('missing or unsupported header and footer pictures');
}
function vmlType(types){
  if(descendants(types,'Default').some(el=>attr(el,'Extension')==='vml'))return;
  const tag=xmlChild(types.documentElement,'Default',{Extension:'vml',ContentType:'application/vnd.openxmlformats-officedocument.vmlDrawing'});
  types.documentElement.prepend(tag);
}
function writePageImages(ctx){
  const {s,i,files,types,xml,pictures}=ctx;
  if(!s.page?.images)return;
  const selected=[...pageImageIds(s.page.headers)].filter(id=>s.page.images[id]);
  if(!selected.length)return;
  vmlType(types);
  const part='xl/drawings/header'+(i+1)+'.vml',rels=newDocument('Relationships',nsPackage);
  const doc=newDocument('xml',null),root=doc.documentElement;
  const ns={o:officeVML,v:'urn:schemas-microsoft-com:vml'};
  for(const [k,v] of Object.entries(ns))root.setAttributeNS('http://www.w3.org/2000/xmlns/','xmlns:'+k,v);
  const tag=(parent,key,attrs={})=>{
    const n=doc.createElementNS(ns[key[0]],key);
    for(const [k,v] of Object.entries(attrs))n.setAttributeNS(k.includes(':')?ns[k[0]]:null,k,v);
    parent.append(n);return n;
  };
  const group=i+1;
  tag(tag(root,'o:shapelayout',{'v:ext':'edit'}),'o:idmap',{'v:ext':'edit',data:group});
  const shape=tag(root,'v:shapetype',{id:'_x0000_t75',coordsize:'21600,21600','o:spt':'75','o:preferrelative':'t',
    path:'m,l21600,0,21600,21600,0,21600xe',filled:'f',stroked:'f'});
  tag(shape,'v:stroke',{joinstyle:'miter'});
  tag(shape,'v:path',{'o:extrusionok':'f',gradientshapeok:'t','o:connecttype':'rect'});
  tag(shape,'o:lock',{'v:ext':'edit',aspectratio:'t'});
  selected.forEach((id,j)=>{
    const item=s.page.images[id],n=group*1024+j+1;
    const style='position:absolute;margin-left:0;margin-top:0;width:'+item.width*.75+'pt;height:'+item.height*.75+'pt;z-index:'+(j+1);
    const image=tag(root,'v:shape',{id,'o:spid':'_x0000_s'+n,type:'#_x0000_t75',style});
    tag(image,'v:imagedata',{'o:relid':addRelationship({rels},'image',pictures.media(item.key)),'o:title':item.alt});
    tag(image,'o:lock',{'v:ext':'edit',rotation:'t'});
  });
  savePart(files,part,doc);savePart(files,relFile(part),rels);
  sheetTag(xml,'legacyDrawingHF',{'r:id':addRelationship(ctx,'vmlDrawing','../'+part.slice(3))});
}
