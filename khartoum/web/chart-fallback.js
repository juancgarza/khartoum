"use strict";
// The XLSX writer is synchronous. Replay only the known numeric SVG marks
// emitted by the modern chart renderers, without loading SVGs, fonts,
// external images or other resources from the source workbook.
function chartPreviewPNG(svg,w,h){
  const canvas=document.createElement('canvas');
  const scale=Math.min(2,1600/w,1250/h);
  canvas.width=Math.ceil(w*scale);canvas.height=Math.ceil(h*scale);
  const ctx=canvas.getContext('2d');
  ctx.scale(scale,scale);
  ctx.fillStyle='#fff';ctx.fillRect(0,0,w,h);
  for(const node of svg.children){
    const value=k=>node.getAttribute(k),n=k=>Number(value(k));
    const type=node.localName,fill=value('fill')||svg.getAttribute('fill'),stroke=value('stroke');
    ctx.save();
    const m=node.transform?.baseVal?.consolidate()?.matrix;
    if(m)ctx.transform(m.a,m.b,m.c,m.d,m.e,m.f);
    ctx.globalAlpha=value('opacity')==null?1:n('opacity');
    if(fill&&fill!=='none')ctx.fillStyle=fill;
    if(stroke){
      ctx.strokeStyle=stroke;ctx.lineWidth=n('stroke-width')||1;
      ctx.lineJoin=value('stroke-linejoin')||'miter';
      if(value('stroke-dasharray'))ctx.setLineDash(value('stroke-dasharray').split(/\s+/).map(Number));
    }
    if(type==='text'){
      ctx.font=(value('font-weight')||400)+' '+(n('font-size')||11)+'px system-ui, Arial, sans-serif';
      ctx.textAlign=value('text-anchor')==='middle'?'center':value('text-anchor')==='end'?'right':'left';
      const text=[node.firstChild?.nodeType===3?node.firstChild.nodeValue:'',n('x'),n('y')];
      if(stroke)ctx.strokeText(...text);
      ctx.fillText(...text);
    }else{
      const path=type==='path'?new Path2D(value('d')):new Path2D();
      if(type==='rect'){
        const box=[n('x'),n('y'),n('width'),n('height')];
        if(node.hasAttribute('rx')&&path.roundRect)path.roundRect(...box,n('rx'));else path.rect(...box);
      }else if(type==='circle')path.arc(n('cx'),n('cy'),n('r'),0,Math.PI*2);
      else if(type==='line'){path.moveTo(n('x1'),n('y1'));path.lineTo(n('x2'),n('y2'))}
      else if(type==='polyline')for(const pt of node.points)path.lineTo(pt.x,pt.y);
      if(fill&&fill!=='none'&&type!=='line'){
        ctx.save();
        if(value('fill-opacity'))ctx.globalAlpha*=n('fill-opacity');
        ctx.fill(path);ctx.restore();
      }
      if(stroke&&stroke!=='none')ctx.stroke(path);
    }
    ctx.restore();
  }
  const png=fromBase64(canvas.toDataURL('image/png').split(',')[1]);
  canvas.width=canvas.height=1;
  return png;
}
function writeChartFallback(ctx,rels,parent,p,id){
  const svg=plotSVG(p,plotData(ctx.s,p)),part='xl/media/chartPreview'+id+'.png';
  ctx.files[part]=chartPreviewPNG(svg,p.width,p.height);
  xmlChild(ctx.types.documentElement,'Override',{PartName:'/'+part,ContentType:'image/png'});
  const rId=addRelationship({rels},'image','../'+part.slice(3));
  const pic=drawNode(parent,'xdr:pic'),nv=drawNode(pic,'xdr:nvPicPr');
  drawNode(nv,'xdr:cNvPr',{...drawingIdentity(p,id,'Chart'),descr:svg.getAttribute('aria-label')});
  drawNode(nv,'xdr:cNvPicPr');
  const fill=drawNode(pic,'xdr:blipFill');
  drawNode(fill,'a:blip',{'r:embed':rId});
  drawNode(drawNode(fill,'a:stretch'),'a:fillRect');
  const props=drawNode(pic,'xdr:spPr'),tr=drawNode(props,'a:xfrm');
  drawNode(tr,'a:off',{x:0,y:0});
  drawNode(tr,'a:ext',{cx:p.width*emu,cy:p.height*emu});
  drawNode(drawNode(props,'a:prstGeom',{prst:'rect'}),'a:avLst');
}
