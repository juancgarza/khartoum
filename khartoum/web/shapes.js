"use strict";
// Preset geometry names are shared by the worksheet, print layout and
// DrawingML. All coordinates below are local to the shape, in CSS pixels.
const shapeTypes=[
  ['textBox','Text box'],['rect','Rectangle'],['roundRect','Rounded rectangle'],['ellipse','Oval'],
  ['diamond','Diamond'],['triangle','Triangle'],['rtTriangle','Right triangle'],['parallelogram','Parallelogram'],
  ['trapezoid','Trapezoid'],['pentagon','Pentagon'],['hexagon','Hexagon'],['octagon','Octagon'],
  ['star5','Five-point star'],['heart','Heart'],['plus','Plus'],['chevron','Chevron'],['homePlate','Pentagon arrow'],
  ['rightArrow','Right arrow'],['leftArrow','Left arrow'],['upArrow','Up arrow'],['downArrow','Down arrow'],
  ['leftRightArrow','Left and right'],['upDownArrow','Up and down'],
  ['wedgeRectCallout','Rectangular callout'],['wedgeRoundRectCallout','Rounded callout'],
  ['flowChartProcess','Process'],['flowChartDecision','Decision'],['flowChartTerminator','Terminator'],
  ['flowChartInputOutput','Input / output'],['flowChartDocument','Document'],
  ['line','Line'],['straightConnector1','Straight connector'],['bentConnector2','Elbow connector'],
  ['bentConnector3','Double elbow'],['curvedConnector3','Curved connector']
];
const shapeType=k=>shapeTypes.find(([type])=>type===k)?.[1];
const shapeLine=k=>k==='line'||k.includes('Connector');
const shapeEnds=[['none','None'],['triangle','Triangle'],['arrow','Open'],['stealth','Stealth'],['diamond','Diamond'],['oval','Circle']];
const shapeDashes=[['solid','Solid'],['dash','Dashed'],['dot','Dotted'],['dashDot','Dash and dot'],['lgDash','Long dash']];
const shapeTextModes=[['horz','Horizontal'],['vert','Clockwise'],['vert270','Counterclockwise'],
  ['wordArtVert','Stacked'],['eaVert','East Asian vertical']];
function validShapeGradient(g){
  return g&&Number.isFinite(g.angle)&&g.angle>=0&&g.angle<360&&Array.isArray(g.stops)&&
    g.stops.length>=2&&g.stops.length<=32&&g.stops.every((s,i)=>Number.isFinite(s?.at)&&s.at>=0&&s.at<=1&&
      (!i||s.at>=g.stops[i-1].at)&&shapeHex(s.color)&&Number.isFinite(s.alpha)&&s.alpha>=0&&s.alpha<=1);
}
const shapeHex=v=>/^#[0-9a-f]{6}$/i.test(v);
function shapeDefaults(kind){
  const t=kind==='textBox',line=shapeLine(kind);
  return {kind,fill:t?'#fffaf3':line?'':'#b91c40',line:line?'#de364e':'',weight:line?2:1,
    dash:'solid',head:'none',tail:line&&kind!=='line'?'triangle':'none',
    ink:t?'#292329':'#ffffff',bold:!t,size:15,align:t?'left':'center',vertical:'center'};
}
function validateShapes(s){
  if(s.shapes!=null&&(!Array.isArray(s.shapes)||s.shapes.length>1024))throw Error('Use up to 1,024 shapes per sheet.');
  const names=new Set();
  for(const p of s.shapes||[]){
    validateObjectAnchor(p);
    if(!shapeType(p.kind)||!p.name||typeof p.name!=='string'||p.name.length>255||names.has(p.name.toLowerCase()))
      throw Error('Use a unique name for each shape.');
    names.add(p.name.toLowerCase());
    for(const k of ['text','link','alt'])if(p[k]!=null&&(typeof p[k]!=='string'||p[k].length>32767))
      throw Error('Use shorter text in the shape.');
    if(p.direction!=null&&!shapeTextModes.some(([id])=>id===p.direction)||p.gradient&&!validShapeGradient(p.gradient))
      throw Error('Invalid text orientation or gradient.');
    if(p.hyperlink&&!validDrawingLink(p.hyperlink))throw Error('Invalid shape hyperlink.');
    if(p.font!=null&&!validRunStyle({font:p.font})||p.runs!=null&&!validTextRuns(p.text,p.runs,546))
      throw Error('Invalid shape text formatting.');
    if([p.fill,p.line,p.ink].some(c=>c!==''&&!shapeHex(c))||!shapeHex(p.ink)||
       !Number.isFinite(p.weight)||p.weight<0||p.weight>128||!Number.isFinite(p.size)||p.size<1||p.size>546||
       p.angle!=null&&(!Number.isFinite(p.angle)||Math.abs(p.angle)>360)||
       !shapeDashes.some(([id])=>id===p.dash)||[p.head,p.tail].some(v=>!shapeEnds.some(([id])=>id===v))||
       !['left','center','right'].includes(p.align)||!['top','center','bottom'].includes(p.vertical))
      throw Error('Invalid shape appearance.');
    for(const k of ['opacity','lineOpacity'])if(p[k]!=null&&(!Number.isFinite(p[k])||p[k]<0||p[k]>1))
      throw Error('Invalid shape transparency.');
  }
}
function newShapeName(s,label){
  const base=(label.trim()||'Shape').slice(0,240);
  let name=base,n=1;
  const taken=new Set((s.shapes||[]).map(p=>p.name.toLowerCase()));
  while(taken.has(name.toLowerCase()))name=base+' '+(++n);
  return name;
}
function shapeText(p,index=book.index){
  if(!p.link)return p.text||'';
  try{
    const {i,range:[x,y]}=formAddress(p.link,index);
    const v=model.getFormattedCellValue(i,y+1,x+1),st=sheetCellStyle(book.sheets[i],x,y);
    return renderedValue(v,numberAt(x,y,v,i),st);
  }catch{return '#REF!'}
}
function shapeGeometry(k,w,h){
  const d=Math.min(w,h),r=Math.min(d/6,22);
  const poly=points=>'M'+points.map(([x,y])=>[w*x,h*y].join(',')).join(' L')+' Z';
  const rect=(rad,bottom=h)=>'M'+rad+' 0 H'+(w-rad)+' Q'+w+' 0 '+w+' '+rad+' V'+(bottom-rad)+
    ' Q'+w+' '+bottom+' '+(w-rad)+' '+bottom+' H'+rad+' Q0 '+bottom+' 0 '+(bottom-rad)+' V'+rad+' Q0 0 '+rad+' 0 Z';
  if(k==='roundRect')return rect(r);
  if(k==='flowChartTerminator')return rect(d/2);
  if(k==='ellipse')return 'M0 '+h/2+' A'+w/2+' '+h/2+' 0 1 0 '+w+' '+h/2+' A'+w/2+' '+h/2+' 0 1 0 0 '+h/2+' Z';
  if(k==='diamond'||k==='flowChartDecision')return poly([[.5,0],[1,.5],[.5,1],[0,.5]]);
  if(k==='triangle')return poly([[.5,0],[1,1],[0,1]]);
  if(k==='rtTriangle')return poly([[0,0],[1,1],[0,1]]);
  if(k==='trapezoid')return poly([[0,0],[1,0],[.8,1],[.2,1]]);
  if(k==='parallelogram'||k==='flowChartInputOutput')return poly([[.18,0],[1,0],[.82,1],[0,1]]);
  if(k==='hexagon')return poly([[0,.5],[.24,0],[.76,0],[1,.5],[.76,1],[.24,1]]);
  if(k==='octagon')return poly([[0,.3],[.3,0],[.7,0],[1,.3],[1,.7],[.7,1],[.3,1],[0,.7]]);
  if(k==='star5'||k==='pentagon'){
    const n=k==='star5'?10:5;
    const points=seq(n).map(i=>{
      const a=i*Math.PI*2/n,rad=n===10&&i%2 ? .19 : .5;
      return [.5+Math.sin(a)*rad,.553-Math.cos(a)*rad*1.106];
    });
    return poly(points);
  }
  if(k==='plus')return poly([[0,.34],[.34,.34],[.34,0],[.66,0],[.66,.34],[1,.34],[1,.66],[.66,.66],[.66,1],[.34,1],[.34,.66],[0,.66]]);
  if(k==='heart')return 'M'+w/2+' '+h+' C'+[-w*.57,h*.25,w*.35,-h*.33,w*.5,h*.13].join(' ')+
    ' C'+[w*.65,-h*.33,w*1.57,h*.25,w*.5,h].join(' ')+' Z';
  if(k==='flowChartDocument')return 'M0 0 H'+w+' V'+h*.83+' C'+[w*.65,h*.54,w*.4,h*1.18,0,h*.9].join(' ')+' Z';
  if(k.endsWith('Callout')){
    const a=k==='wedgeRoundRectCallout'?r:0,b=h*.8;
    return 'M'+a+' 0 H'+(w-a)+' Q'+w+' 0 '+w+' '+a+' V'+(b-a)+' Q'+w+' '+b+' '+(w-a)+' '+b+
      ' H'+w*.46+' L'+w*.16+' '+h+' L'+w*.25+' '+b+' H'+a+' Q0 '+b+' 0 '+(b-a)+' V'+a+' Q0 0 '+a+' 0 Z';
  }
  if(k==='chevron'||k==='homePlate')return poly([[0,0],[.78,0],[1,.5],[.78,1],[0,1],[k==='chevron' ? .22 : 0,.5]]);
  if(k.endsWith('Arrow')){
    const vertical=['downArrow','upArrow','upDownArrow'].includes(k),rev=k==='leftArrow'||k==='upArrow';
    const tip=Math.min(.4,(vertical?w/h:h/w)*.5);
    const points=[[0,.25],[1-tip,.25],[1-tip,0],[1,.5],[1-tip,1],[1-tip,.75],[0,.75]];
    if(k==='leftRightArrow'||k==='upDownArrow'){
      points[0][0]=points[6][0]=tip;points.push([tip,1],[0,.5],[tip,0]);
    }
    return poly(points.map(([x,y])=>vertical?[y,rev?1-x:x]:[rev?1-x:x,y]));
  }
  if(k==='bentConnector2')return 'M0 0 H'+w+' V'+h;
  if(k==='bentConnector3')return 'M0 0 H'+w/2+' V'+h+' H'+w;
  if(k==='curvedConnector3')return 'M0 0 C'+[w*.65,0,w*.35,h,w,h].join(' ');
  if(shapeLine(k))return 'M0 0 L'+w+' '+h;
  return rect(0);
}
