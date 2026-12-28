"use strict";
function writeShapeColor(parent,color,opacity){
  if(!color){drawNode(parent,'a:noFill');return}
  const rgb=drawNode(drawNode(parent,'a:solidFill'),'a:srgbClr',{val:color.slice(1).toUpperCase()});
  if(opacity!=null&&opacity<1)drawNode(rgb,'a:alpha',{val:Math.round(opacity*100000)});
}
function writeShapeGradient(parent,p){
  const grad=drawNode(parent,'a:gradFill'),list=drawNode(grad,'a:gsLst');
  for(const stop of p.gradient.stops){
    const gs=drawNode(list,'a:gs',{pos:Math.round(stop.at*100000)});
    const rgb=drawNode(gs,'a:srgbClr',{val:stop.color.slice(1).toUpperCase()});
    const alpha=stop.alpha*(p.opacity??1);
    if(alpha<1)drawNode(rgb,'a:alpha',{val:Math.round(alpha*100000)});
  }
  drawNode(grad,'a:lin',{ang:Math.round(p.gradient.angle*60000)%21600000,scaled:p.gradient.scaled?1:0});
}
function shapeBody(node,p,caption,linkedId){
  const body=drawNode(node,'xdr:txBody');
  drawNode(body,'a:bodyPr',{wrap:'square',vert:p.direction,anchor:({top:'t',center:'ctr',bottom:'b'})[p.vertical],
    lIns:6*emu,rIns:6*emu,tIns:2*emu,bIns:2*emu});
  drawNode(body,'a:lstStyle');
  const runs=!p.link&&p.runs||[];
  let at=0,i=0;
  for(const line of caption.split('\n')){
    const paragraph=drawNode(body,'a:p');
    drawNode(paragraph,'a:pPr',{algn:({left:'l',center:'ctr',right:'r'})[p.align]});
    const end=at+line.length;
    do{
      while(i<runs.length&&runs[i].end<=at)i++;
      const stop=Math.min(runs[i]?.end??end,end);
      const run=linkedId?drawNode(paragraph,'a:fld',{type:'TxLink',
        id:'{'+linkedId.toString(16).toUpperCase().padStart(8,'0')+'-430A-44B0-92CC-'+at.toString(16).toUpperCase().padStart(12,'0')+'}'}):
        drawNode(paragraph,'a:r');
      const st={...p,...runs[i]?.style};
      const props=drawNode(run,'a:rPr',{sz:Math.max(100,Math.round(st.size*75)),b:st.bold?1:0,i:st.italic?1:0,
        u:st.underline==='double'?'dbl':st.underline?'sng':null,strike:st.strike?'sngStrike':null,
        baseline:st.script==='superscript'?30000:st.script==='subscript'?-25000:null});
      writeShapeColor(props,st.color||p.ink);
      if(st.font)drawNode(props,'a:latin',{typeface:st.font});
      drawNode(run,'a:t',{},escapeExcelText(caption.slice(at,stop)));
      at=stop;
    }while(at<end);
    at++;
  }
}
function writePresetShape(ctx,doc,rels,p,id,valuesOnly){
  const anchor=drawNode(doc.documentElement,'xdr:oneCellAnchor');
  const from=drawNode(anchor,'xdr:from'),dims={cx:p.width*emu,cy:p.height*emu};
  for(const [k,v] of Object.entries({col:p.x,colOff:p.dx*emu,row:p.y,rowOff:p.dy*emu}))drawNode(from,'xdr:'+k,{},v);
  drawNode(anchor,'xdr:ext',dims);
  // Only sp has textlink and txBody. Keep annotated lines editable.
  const line=shapeLine(p.kind)&&!p.link&&!p.text;
  let link;
  if(p.link&&!valuesOnly){
    try{formAddress(p.link,ctx.i);link=p.link}
    catch{ctx.warnings.add('A shape could only be saved as static text.')}
  }
  const el=drawNode(anchor,line?'xdr:cxnSp':'xdr:sp',line?{}:{textlink:link});
  const nv=drawNode(el,line?'xdr:nvCxnSpPr':'xdr:nvSpPr');
  writeDrawingLink(p,drawNode(nv,'xdr:cNvPr',{id,name:p.name,descr:p.alt||null,hidden:p.hidden?1:null}),rels);
  drawNode(nv,line?'xdr:cNvCxnSpPr':'xdr:cNvSpPr',{txBox:p.kind==='textBox'?1:null});
  const pr=drawNode(el,'xdr:spPr');
  const xf=drawNode(pr,'a:xfrm',{rot:p.angle?Math.round(p.angle*60000):null,flipH:p.flipX?1:null,flipV:p.flipY?1:null});
  drawNode(xf,'a:off',drawingLocation(ctx,p,emu));
  drawNode(xf,'a:ext',dims);
  drawNode(drawNode(pr,'a:prstGeom',{prst:p.kind==='textBox'?'rect':p.kind}),'a:avLst');
  if(!line){
    if(p.gradient)writeShapeGradient(pr,p);else writeShapeColor(pr,p.fill,p.opacity);
  }
  const stroke=drawNode(pr,'a:ln',{w:Math.round(p.weight*emu)});
  writeShapeColor(stroke,p.line,p.lineOpacity);
  drawNode(stroke,'a:prstDash',{val:p.dash});
  for(const end of ['head','tail'])drawNode(stroke,'a:'+end+'End',{type:p[end]});
  if(!line)shapeBody(el,p,shapeText(p,ctx.i),link&&id);
  drawNode(anchor,'xdr:clientData',{fPrintsWithSheet:p.print===false?0:null});
}
