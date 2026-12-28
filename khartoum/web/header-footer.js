"use strict";
// Format Excel's compact header/footer language with text nodes and
// previously validated local image assets. Never load URLs from a field.
function pageCaption(raw,context){
  const line=element('div','paper-caption');
  const parts=[0,1,2].map(()=>element('div'));
  let part=1,text='',style={};
  function write(){
    if(!text)return;
    const span=element('span','',text);
    Object.assign(span.style,style);
    parts[part].append(span);text='';
  }
  const {index,total,sheet,date}=context;
  const fields={A:sheet,F:book.name,P:index,N:total,D:date.toLocaleDateString(),
    T:date.toLocaleTimeString(undefined,{hour:'2-digit',minute:'2-digit'}),Z:'',G:''};
  const toggles={B:['fontWeight','bold'],I:['fontStyle','italic'],U:['textDecoration','underline'],
    E:['textDecoration','underline double'],S:['textDecoration','line-through'],
    X:['verticalAlign','super'],Y:['verticalAlign','sub']};
  for(let i=0;i<raw.length;i++){
    if(raw[i]!=='&'||i+1===raw.length){text+=raw[i];continue}
    const key=raw[++i].toUpperCase();
    if(key==='&'){text+='&';continue}
    if(key==='G'&&context.field){
      write();
      const pic=context.images?.[pageImageId(context.field,'LCR'[part])];
      const source=pic&&(pic.item||assetByKey(pic.key));
      if(source){
        const img=element('img','page-picture');
        img.src=pictureURL(source);img.alt=pic.alt;
        img.style.width=pic.width+'px';img.style.height=pic.height+'px';
        parts[part].append(img);
      }
      continue;
    }
    if(Object.hasOwn(fields,key)){
      let v=fields[key];
      if(key==='P'){
        const delta=/^[+-]\d+/.exec(raw.slice(i+1));
        if(delta){v+=Number(delta[0]);i+=delta[0].length}
      }
      text+=v;continue;
    }
    write();
    if('LCR'.includes(key)){
      part='LCR'.indexOf(key);style={};
    }else if(Object.hasOwn(toggles,key)){
      const [prop,v]=toggles[key];
      style[prop]=style[prop]===v?'':v;
    }else if(key==='"'){
      const end=raw.indexOf('"',i+1);
      if(end<0)continue;
      const [face,format='']=raw.slice(i+1,end).split(',');
      if(/^[\p{L}\d _-]{1,50}$/u.test(face)&&face!=='-')style.fontFamily='"'+face+'",sans-serif';
      style.fontWeight=/bold/i.test(format)?'bold':'';
      style.fontStyle=/italic/i.test(format)?'italic':'';
      i=end;
    }else if(key==='K'){
      const color=raw.slice(i+1,i+7);
      if(/^[a-f0-9]{6}$/i.test(color))style.color='#'+color;
      if(/^(?:[a-f0-9]{6}|\d\d[+-]\d{3})$/i.test(color))i+=6;
    }else if(/\d/.test(key)){
      const number=/^\d{1,3}/.exec(raw.slice(i))[0];
      style.fontSize=Math.min(144,Math.max(1,+number))+'pt';i+=number.length-1;
    }else if(!'OH'.includes(key))text+='&'+raw[i];
  }
  write();line.append(...parts);
  for(let i=0;i<3;i++)if(parts[i].childElementCount){
    // A lone title may occupy the full width. Reserve separate columns when
    // more than one part is present so the strings never overlap.
    const only=parts.every((p,j)=>j===i||!p.childElementCount);
    parts[i].style.gridColumn=only?'1/-1':String(i+1);
    parts[i].style.textAlign=['left','center','right'][i];
  }else parts[i].remove();
  return line;
}
function pageCaptions(leaf,part,plan,at){
  const {paper,sheetName,first}=part,settings=book.sheets[part.index].page;
  const headers=settings?.headers;
  if(headers&&pageFields.some(k=>headers[k])){
    const index=(settings.first||1)+(settings.first?at-first:at);
    const prefix=first===at&&headers.differentFirst?'first':headers.differentOddEven&&index%2===0?'even':'odd';
    const ctx={index,total:plan.pages.length,sheet:sheetName,date:plan.date};
    for(const [field,edge,offset] of [['Header','top',paper.header],['Footer','bottom',paper.footer]]){
      const raw=headers[prefix+field];if(!raw)continue;
      const row=pageCaption(raw,{...ctx,images:settings.images,field:prefix+field}),align=headers.alignWithMargins!==false;
      const avail=(edge==='top'?paper.top:paper.bottom)-offset;
      Object.assign(row.style,{left:(align?paper.margin:32)+'px',right:(align?paper.right:32)+'px',
        [edge]:offset+'px',maxHeight:row.querySelector('img')?'none':Math.max(0,avail)+'px'});
      leaf.append(row);
    }
  }else{
    const head=group(element("b","",sheetName),flexSpace(),element("span","",book.name));
    const foot=group(element("span","",pageLabel(part)),flexSpace(),element("span","",(at+1)+" / "+plan.pages.length));
    head.className="row paper-head";foot.className="row paper-foot";
    for(const el of [head,foot]){
      el.style.left=paper.margin+"px";el.style.right=paper.right+"px";
    }
    head.style.top=Math.min(28,paper.top-36)+"px";foot.style.bottom=Math.min(22,paper.bottom-29)+"px";
    leaf.append(head,foot);
  }
}
