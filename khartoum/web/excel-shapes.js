"use strict";
// DrawingML uses scheme colors with a sequence of scalar modifiers. Keep
// the resolved color when moving an object into a workbook with a new theme.
function drawingColor(parent,theme,fallback){
  if(!parent)return fallback;
  if(child(parent,'noFill'))return '';
  const source=child(parent,'solidFill')||firstTag(child(parent,'gradFill'),'gs')||parent;
  const rgb=child(source,'srgbClr'),scheme=child(source,'schemeClr'),sys=child(source,'sysClr');
  const key=attr(scheme,'val');
  const colors=['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'];
  const id=({bg1:0,tx1:1,bg2:2,tx2:3})[key]??colors.indexOf(key);
  const base=scheme?theme[id]:'#'+(attr(rgb,'val')||attr(sys,'lastClr'));
  if(!shapeHex(base))return fallback;
  const parts=base.slice(1).match(/../g).map(v=>parseInt(v,16));
  for(const tag of (rgb||scheme||sys)?.children||[]){
    const n=Number(attr(tag,'val'))/100000;
    if(!Number.isFinite(n))continue;
    for(let i=0;i<3;i++){
      if(tag.localName==='tint')parts[i]=255-(255-parts[i])*n;
      if(tag.localName==='shade'||tag.localName==='lumMod')parts[i]*=n;
      if(tag.localName==='lumOff')parts[i]+=255*n;
    }
  }
  return '#'+parts.map(v=>Math.min(255,Math.max(0,Math.round(v))).toString(16).padStart(2,'0')).join('');
}
function drawingGradient(node,theme){
  const grad=child(node,'gradFill'),line=child(grad,'lin');
  if(!line)return;
  const stops=childrenNamed(child(grad,'gsLst'),'gs').map(gs=>{
    const alpha=firstTag(gs,'alpha');
    return {at:Number(attr(gs,'pos'))/100000,color:drawingColor(gs,theme,''),alpha:alpha?Number(attr(alpha,'val'))/100000:1};
  }).sort((a,b)=>a.at-b.at);
  const g={angle:+attr(line,'ang')/60000,scaled:flag(line,'scaled'),stops};
  if(validShapeGradient(g))return g;
}
function drawingOpacity(node){
  const alpha=firstTag(child(node,'solidFill'),'alpha');
  if(alpha&&/^\d+$/.test(attr(alpha,'val')))return Math.min(1,+attr(alpha,'val')/100000);
}
function shapeRunProps(base,node,theme){
  const st={...base};
  if(!node)return st;
  const size=+attr(node,'sz')/75;
  if(Number.isFinite(size)&&size>0)st.size=Math.min(546,Math.max(1,size));
  if(node.hasAttribute('b'))st.bold=flag(node,'b');
  if(node.hasAttribute('i'))st.italic=flag(node,'i');
  if(node.hasAttribute('u'))st.underline=attr(node,'u')==='dbl'?'double':!['0','none'].includes(attr(node,'u'));
  if(node.hasAttribute('strike'))st.strike=attr(node,'strike')!=='noStrike';
  if(node.hasAttribute('baseline'))st.script=+attr(node,'baseline')>0?'superscript':+attr(node,'baseline')<0?'subscript':'baseline';
  const font=attr(child(node,'latin'),'typeface');
  if(font&&!font.startsWith('+')&&validRunStyle({font}))st.font=font;
  st.color=drawingColor(node,theme,st.color)||st.color;
  return st;
}
function shapeParagraphs(p,tx,theme,warnings){
  if(!tx)return;
  let first,previous;
  const defaults={bold:false,italic:false,underline:false,strike:false,script:'baseline',size:p.size,color:p.ink};
  const runs=[];
  function append(str,props){
    if(!str)return;
    const limit=32767-p.text.length;
    if(str.length>limit){
      warnings.add('truncated shape text');
      str=str.slice(0,runBoundary(str,limit)?limit:Math.max(0,limit-1));
    }
    if(!str)return;
    first??=props;
    previous=props;
    const diff={};
    for(const [key,v] of Object.entries(props))if(v!==first[key])diff[key]=v;
    if(first.font&&!props.font)diff.font='Arial';
    p.text+=str;
    pushTextRun(runs,p.text.length,diff);
  }
  const list=child(tx,'lstStyle');
  for(const [i,para] of childrenNamed(tx,'p').entries()){
    const pr=child(para,'pPr'),level=child(list,'lvl'+(+attr(pr,'lvl')+1)+'pPr');
    const base=shapeRunProps(shapeRunProps(defaults,child(level,'defRPr'),theme),child(pr,'defRPr'),theme);
    if(i)append('\n',previous||base);
    for(const run of para.children){
      if(run.localName==='br')append('\n',previous||base);
      else if(run.localName==='r'||run.localName==='fld'){
        const value=readExcelString(child(run,'t')?.textContent||'').replace(/\r\n?/g,'\n');
        append(value,shapeRunProps(base,child(run,'rPr'),theme));
        if(run.localName==='fld'&&!(p.link&&attr(run,'type')==='TxLink'))warnings.add('drawing fields opened as text');
      }
    }
  }
  const props=first||shapeRunProps(defaults,firstTag(tx,'rPr')||firstTag(tx,'defRPr')||firstTag(tx,'endParaRPr'),theme);
  p.bold=props.bold;p.italic=props.italic;p.size=props.size;p.ink=props.color;
  if(props.font)p.font=props.font;
  if(props.underline)p.underline=props.underline;
  if(props.strike)p.strike=true;
  if(props.script!=='baseline'){
    for(const r of runs)r.style={script:props.script,...r.style};
  }
  if(runs.some(r=>Object.keys(r.style).length))p.runs=runs;
}
function readPresetShape(s,sp,at,theme,warnings,print,links){
  validateObjectAnchor(at);
  if((s.shapes?.length||0)>=1024){warnings.add('extra shapes');return}
  const connector=sp.localName==='cxnSp';
  const nv=firstTag(sp,'cNvPr'),pr=child(sp,'spPr'),style=child(sp,'style'),xf=child(pr,'xfrm');
  const line=child(pr,'ln'),tx=child(sp,'txBody'),body=child(tx,'bodyPr');
  let kind=attr(child(pr,'prstGeom'),'prst');
  if(kind==='rect'&&flag(firstTag(sp,'cNvSpPr'),'txBox'))kind='textBox';
  if(!shapeType(kind)){
    kind=connector?'straightConnector1':'rect';
    warnings.add('some shape outlines simplified');
  }
  const p={...at,...shapeDefaults(kind),text:'',name:newShapeName(s,attr(nv,'name')||shapeType(kind))};
  readDrawingLink(p,nv,links,warnings);
  if(attr(nv,'descr'))p.alt=attr(nv,'descr').slice(0,32767);
  if(flag(nv,'hidden'))p.hidden=true;
  if(print==='0'||print==='false')p.print=false;
  if(attr(sp,'macro'))warnings.add('shape macro assignments omitted');
  if(attr(sp,'textlink'))p.link=attr(sp,'textlink').replace(/^=/,'').slice(0,32767);
  if(flag(xf,'flipH'))p.flipX=true;
  if(flag(xf,'flipV'))p.flipY=true;
  if(+attr(xf,'rot'))p.angle=(+attr(xf,'rot')/60000)%360;
  const styleColor=(tag,fb)=>{
    const n=child(style,tag);
    return n?.hasAttribute('idx')&&attr(n,'idx')==='0'?'':drawingColor(n,theme,fb);
  };
  p.fill=drawingColor(pr,theme,styleColor('fillRef',''));
  p.line=drawingColor(line,theme,styleColor('lnRef',shapeLine(kind)?'#333333':''));
  p.ink=styleColor('fontRef',p.fill?'#ffffff':'#171717')||'#171717';
  shapeParagraphs(p,tx,theme,warnings);
  p.opacity=drawingOpacity(pr);p.lineOpacity=drawingOpacity(line);
  if(child(pr,'gradFill'))p.gradient=drawingGradient(pr,theme);
  const direction=attr(body,'vert');
  if(direction&&direction!=='horz'){
    if(shapeTextModes.some(([id])=>id===direction))p.direction=direction;
    else warnings.add('some vertical shape text opened horizontally');
  }
  const weight=+attr(line,'w')/emu;
  if(Number.isFinite(weight)&&weight>0)p.weight=Math.min(weight,128);
  const dash=attr(child(line,'prstDash'),'val').replace(/^sys([A-Z])/,(_,ch)=>ch.toLowerCase());
  if(shapeDashes.some(([id])=>id===dash))p.dash=dash;
  for(const key of ['head','tail']){
    const type=attr(child(line,key+'End'),'type');
    if(shapeEnds.some(([id])=>id===type))p[key]=type;
    else p[key]='none';
  }
  p.align=({l:'left',ctr:'center',r:'right'})[attr(firstTag(tx,'pPr'),'algn')]||p.align;
  p.vertical=({t:'top',ctr:'center',b:'bottom'})[attr(body,'anchor')]||p.vertical;
  if(child(pr,'gradFill')&&!p.gradient||child(pr,'pattFill')||child(pr,'blipFill'))warnings.add('some shape fills simplified');
  (s.shapes??=[]).push(p);
}
// Nested group coordinates are in the group's own child rectangle.
// Flatten them to worksheet anchors so every child stays editable.
function readShapeGroup(s,group,at,theme,warnings,print,links,depth=0){
  if(depth>6)throw Error('Nested drawing group limit.');
  const tr=child(child(group,'grpSpPr'),'xfrm'),off=child(tr,'chOff'),ext=child(tr,'chExt');
  const dx=at.width/(+attr(ext,'cx')||1),dy=at.height/(+attr(ext,'cy')||1);
  warnings.add('drawing groups opened as individual shapes');
  for(const sp of group.children){
    if(!['sp','cxnSp','grpSp'].includes(sp.localName)){
      if(['pic','graphicFrame'].includes(sp.localName))warnings.add('non-shape objects in a drawing group');
      continue;
    }
    const xf=firstTag(sp,'xfrm'),start=child(xf,'off'),size=child(xf,'ext');
    const pos={...at,dx:at.dx+Math.round((+attr(start,'x')-+attr(off,'x'))*dx),
      dy:at.dy+Math.round((+attr(start,'y')-+attr(off,'y'))*dy),
      width:Math.max(1,Math.round(+attr(size,'cx')*dx)),height:Math.max(1,Math.round(+attr(size,'cy')*dy))};
    if(sp.localName==='grpSp')readShapeGroup(s,sp,pos,theme,warnings,print,links,depth+1);
    else readPresetShape(s,sp,pos,theme,warnings,print,links);
  }
}
function readShapeDrawing(container,s,theme,warnings,defaults,links){
  const anchor=container.localName==='AlternateContent'?
    Array.from(firstTag(container,'Choice')?.children||[]).find(n=>n.localName.endsWith('Anchor')):container;
  if(firstTag(container,'chart'))return false;
  const sp=child(anchor,'sp')||child(anchor,'cxnSp')||child(anchor,'grpSp');
  if(!sp)return false;
  try{
    const at=readDrawingAnchor(anchor,s,firstTag(sp,'xfrm'),defaults);
    const print=attr(child(anchor,'clientData'),'fPrintsWithSheet');
    if(sp.localName==='grpSp')readShapeGroup(s,sp,at,theme,warnings,print,links);
    else readPresetShape(s,sp,at,theme,warnings,print,links);
  }catch{warnings.add('unsupported drawing positions')}
  return true;
}
