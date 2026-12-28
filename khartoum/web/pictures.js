"use strict";
// Workbook images are immutable raster data, shared by cell values, IMAGE
// results and drawings. Network addresses are never used as an <img> src.
const pictureFailures=new WeakMap();
const pictureFileLimit=8*1024*1024,pictureBookLimit=32*1024*1024;
const pictureExtensions={png:'png',jpeg:'jpg',gif:'gif',bmp:'bmp',webp:'webp','x-icon':'ico'};
function pictureType(bytes){
  const a=(...values)=>values.every((v,i)=>bytes[i]===v);
  const tag=(start,n)=>String.fromCharCode(...bytes.slice(start,start+n));
  if(a(137,80,78,71,13,10,26,10))return 'png';
  if(a(255,216,255))return 'jpeg';
  if(/^GIF8[79]a$/.test(tag(0,6)))return 'gif';
  if(tag(0,2)==='BM')return 'bmp';
  if(tag(0,4)==='RIFF'&&tag(8,4)==='WEBP')return 'webp';
  if(a(0,0,1,0))return 'x-icon';
  throw Error('Choose a PNG, JPEG, GIF, BMP, WebP or ICO picture.');
}
function pictureSource(source){
  if(typeof source!=='string'||!/^https:\/\//i.test(source)||/[\x00-\x1f]/.test(source)||source.length>32767)
    throw Error('Enter an HTTPS image URL.');
  const url=new URL(source);
  if(url.protocol!=='https:'||url.username||url.password)throw Error('Use an HTTPS address without credentials.');
  return url;
}
function newPictureAsset(bytes){
  if(!bytes.length||bytes.length>pictureFileLimit)throw Error('Choose a picture up to 8 MiB.');
  return {type:pictureType(bytes),data:toBase64(bytes)};
}
function pictureURL(item){return 'data:image/'+item.type+';base64,'+item.data}
function pictureBytes(item){return Math.floor(item.data.length*3/4)-(item.data.endsWith('==')?2:item.data.endsWith('=')?1:0)}
function registerPicture(target,item){
  const media=target.media??=[];
  let total=0;
  for(const v of media){
    if(v.data===item.data)return v.key;
    total+=pictureBytes(v);
  }
  if(total+pictureBytes(item)>pictureBookLimit||media.length>=2048)
    throw Error('A workbook can store 2,048 different pictures and up to 32 MiB of picture data.');
  let n=media.length+1;
  while(media.some(v=>v.key==='p'+n))n++;
  const key='p'+n;
  media.push({key,type:item.type,data:item.data});return key;
}
function validatePictures(next){
  if(!Array.isArray(next.media??[])||!Array.isArray(next.imageSources??[])||next.media?.length>2048)
    throw Error('Invalid picture library.');
  const keys=new Set(),sources=new Set();
  let size=0;
  for(const item of next.media||[]){
    if(typeof item?.key!=='string'||!/^p[1-9]\d{0,8}$/.test(item?.key)||keys.has(item.key)||typeof item.data!=='string'||
      item.data.length>4*Math.ceil(pictureFileLimit/3)||item.data.length%4||/[^a-z0-9+/=]/i.test(item.data)||
      pictureType(fromBase64(item.data))!==item.type)throw Error('Invalid workbook picture.');
    size+=pictureBytes(item);
    if(size>pictureBookLimit||pictureBytes(item)>pictureFileLimit)throw Error('Workbook pictures are too large.');
    keys.add(item.key);
  }
  for(const v of next.imageSources||[]){
    pictureSource(v?.source);
    if(sources.has(v.source)||!keys.has(v.key))throw Error('Invalid picture source.');
    sources.add(v.source);
  }
  for(const s of next.sheets){
    if(s.pictures!=null&&(typeof s.pictures!=='object'||Array.isArray(s.pictures)))throw Error('Invalid pictures.');
    for(const [addr,key] of Object.entries(s.pictures||{})){
      const [x,y]=position(addr),text=s.rows[y]?.[x];
      if(!keys.has(key)||x>=maxCols||y>=maxRows||!text||/^[+@=]/.test(text))throw Error('Invalid picture at '+addr+'.');
    }
    for(const page of [s.page,...(s.customViews||[]).map(p=>p.page)])if(page?.images){
      const ids=pageImageIds(page.headers);
      for(const [id,item] of Object.entries(page.images)){
        if(!ids.has(id)||!validPageImage(item)||item.item!=null||!keys.has(item.key))throw Error('Invalid page image.');
      }
    }
    if(s.drawings!=null){
      if(!Array.isArray(s.drawings)||s.drawings.length>512)throw Error('Invalid picture drawings.');
      for(const item of s.drawings)validatePictureDrawing(item,keys);
    }
  }
}
function livePictureAssets(source){
  if(!source.media)return;
  const used=new Set((source.imageSources||[]).map(v=>v.key));
  for(const s of source.sheets){
    for(const key of Object.values(s.pictures||{}))used.add(key);
    for(const v of s.drawings||[])used.add(v.key);
    for(const page of [s.page,...(s.customViews||[]).map(p=>p.page)]){
      for(const v of Object.values(page?.images||{}))used.add(v.key);
    }
  }
  return source.media.filter(v=>used.has(v.key));
}
function assetByKey(key,source=book){return source.media?.find(v=>v.key===key)}
function setCellPicture(x,y,key){
  const s=current(),addr=ref(x,y);
  if(key)(s.pictures??={})[addr]=key;
  else if(s.pictures)delete s.pictures[addr];
}
function storedPicture(x,y){
  const info=model.getCell(book.index,y+1,x+1)?.rich?.picture;
  return info?.key?info:null;
}
function paintPicture(td,span,x,y,printing){
  const cell=model.getCell(book.index,y+1,x+1),info=cell?.rich?.picture;
  if(cell?.type===16&&['#BLOCKED!','#CONNECT!'].includes(cell.text)&&!printing&&(model.imageRequests.length||pictureFailures.get(book)?.size)){
    const el=button('Review blocked pictures','FileImage',()=>pictureSources());
    el.className='picture-request';el.tabIndex=-1;el.onpointerdown=e=>e.stopPropagation();
    td.prepend(el);
  }
  if(!info?.key)return;
  const asset=assetByKey(info.key);
  if(!asset)return;
  const img=element('img','cell-picture');
  img.src=pictureURL(asset);img.alt=cell.text;img.draggable=false;
  img.dataset.mode=String(info.sizing);
  if(info.sizing===3){
    if(info.width)img.style.width=info.width+'px';
    if(info.height)img.style.height=info.height+'px';
  }
  td.classList.add('pictured');span.replaceChildren(img);
}
