"use strict";
// Dimensions below are in worksheet pixels. The grid's zoom and the page
// scale are applied by their containers and must not be counted again.
const textAlignments=[['','General'],['left','Left'],['center','Center'],['right','Right'],['fill','Fill'],
  ['justify','Justify'],['centerContinuous','Center across selection'],['distributed','Distributed']];
const verticalAlignments=[['top','Top'],['center','Center'],['bottom','Bottom'],['justify','Justify'],['distributed','Distributed']];
function alignmentIndent(st){
  return st.indent?Math.round(st.indent*3*(cellMeasure(' ',{font:st.font,size:st.size})-24)):0;
}
function alignedDimensions(text,st,width){
  const size=+st.size||13,indent=alignmentIndent(st);
  const inner=Math.max(5,width-indent-22),lines=text.split('\n');
  const line=Math.ceil(size*1.4);
  if(st.rotation===255){
    let chars=0;
    for(const part of lines)chars=Math.max(chars,Array.from(part).length);
    return {width:lines.length*line+indent+22,height:chars*Math.ceil(size*1.43)+12};
  }
  let count=0,natural=0;
  for(const part of lines){
    const measured=cellMeasure(part,st)-24;
    natural=Math.max(natural,measured+4);
    count+=st.wrap?Math.max(1,Math.ceil(measured/inner)):1;
  }
  if(!st.rotation)return {width:natural+indent+20,height:Math.ceil(count*size*1.4)+10};
  const theta=Math.abs(st.rotation)*Math.PI/180,cos=Math.cos(theta),sin=Math.sin(theta);
  const length=st.wrap?Math.min(natural,inner):natural,thickness=line*count;
  return {width:Math.ceil(cos*length+sin*thickness)+10+indent,height:Math.ceil(sin*length+cos*thickness)+10,
    length,thickness,cos,sin};
}
function cellLayoutBox(x,y,printing){
  if(printing&&printing.w)return printing;
  const {x:cols,y:rows}=gridState;
  const m=mergeAt(x,y);
  if(m)return {w:cols.start(m[2]+1)-cols.start(m[0]),h:rows.start(m[3]+1)-rows.start(m[1])};
  return {w:cols.size(x),h:rows.size(y)};
}
function paintAlignment(cell,span,st,box,numeric=false){
  const text=span.textContent;
  if(st.direction)span.dir=st.direction;
  if(st.align==='centerContinuous')cell.style.textAlign='center';
  if(st.align==='distributed'||st.align==='justify'){
    cell.style.textAlign='justify';span.style.whiteSpace='pre-wrap';span.style.overflowWrap='anywhere';
    if(st.align==='distributed'){span.style.textAlignLast='justify';span.style.textJustify='inter-character'}
  }
  if(!text)return;
  const {w,h}=box,style=span.style;
  const align=st.align||(st.rotation===255?'center':(numeric||st.direction==='rtl')?'right':'left');
  const indent=Math.min(alignmentIndent(st),Math.max(0,w-26));
  const anchor=align==='right'?1:(align==='center'||align==='centerContinuous')?0.5:0;
  const vertical=st.vertical==='top'?0:st.vertical==='bottom'?1:.5;
  if(st.rotation){
    cell.classList.add('oriented');
    const metrics=alignedDimensions(text,st,w),space=Math.max(2,w-indent-6);
    const stack=st.rotation===255;
    let width,height,dx,dy,scale=1;
    if(stack){
      style.writingMode='vertical-rl';style.textOrientation='upright';
      width=Math.min(space,metrics.width-22-indent);
      height=Math.min(h-4,metrics.height-6);
      dx=width;dy=height;
    }else{
      const {length,thickness,cos,sin}=metrics;
      if(st.shrink&&!st.wrap)scale=Math.min(1,space/(cos*length+sin*thickness),(h-4)/(sin*length+cos*thickness));
      scale=Math.max(.01,scale);
      const maxW=cos>.0001?(space/scale-sin*thickness)/cos:length;
      const maxH=(Math.max(4,h-4)/scale-cos*thickness)/sin;
      width=Math.max(5,Math.min(length,maxW,maxH));height=thickness;
      dx=(width*cos+height*sin)*scale;dy=(width*sin+height*cos)*scale;
    }
    const left=3+(anchor===1?0:indent)+(space-dx)*anchor+dx/2;
    const top=2+(h-4-dy)*vertical+dy/2;
    Object.assign(style,{position:'absolute',left:left+'px',top:top+'px',width:width+'px',height:height+'px',
      textAlign:'center',lineHeight:Math.ceil((+st.size||13)*1.4)+'px',maxHeight:'none',pointerEvents:'none',
      transformOrigin:'center',transform:'translate(-50%,-50%) rotate('+(stack?0:-st.rotation)+'deg) scale('+scale+')'});
    return;
  }
  if(indent)style[anchor===1?'paddingRight':'paddingLeft']=indent+'px';
  if(st.shrink&&!st.wrap&&!text.includes('\n')){
    const actual=cellMeasure(text,st)-22,available=Math.max(1,w-indent-24);
    if(actual>available){
      const scale=available/actual;
      style.fontSize=Math.max(1,Math.floor((+st.size||13)*scale*10)/10)+'px';
    }
  }
  if(st.align==='fill'&&!span.childElementCount&&!text.includes('\n')){
    const width=cellMeasure(text,st)-24;
    const repeats=Math.min(Math.floor((w-indent-22)/Math.max(1,width)),Math.floor(32767/text.length));
    if(repeats>1)span.textContent=text.repeat(repeats);
  }
  if(st.vertical==='justify'||st.vertical==='distributed'){
    const lines=text.split('\n').length;
    style.lineHeight=Math.max(1,(h-4)/lines)+'px';
  }
}
function needsAlignment(st){
  return st.rotation||st.indent||st.shrink||st.direction||st.vertical==='distributed'||st.vertical==='justify'||
    st.align&&st.align!=='left'&&st.align!=='center'&&st.align!=='right';
}
