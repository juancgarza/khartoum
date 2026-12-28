"use strict";
// Low-to-high member indices match ST_IconSetType and x14:cfIcon. Each
// symbol is drawn with vector primitives for the grid and printed page.
const iconFamilies={
  '3TrafficLights1':'Traffic lights','3TrafficLights2':'Framed traffic lights','4TrafficLights':'Four lights',
  '3Arrows':'Three arrows','4Arrows':'Four arrows','5Arrows':'Five arrows',
  '3ArrowsGray':'Three gray arrows','4ArrowsGray':'Four gray arrows','5ArrowsGray':'Five gray arrows',
  '3Flags':'Flags','3Signs':'Signs','3Symbols':'Circled symbols','3Symbols2':'Symbols','3Triangles':'Triangles',
  '3Stars':'Stars','4RedToBlack':'Red to black','4Rating':'Four bars','5Rating':'Five bars',
  '5Quarters':'Quarters','5Boxes':'Boxes'
};
const newIconFamilies=new Set(['3Stars','3Triangles','5Boxes']);
function iconThresholds(family){
  const count=+family[0];
  return seq(count).map(i=>({cfvo:{Percent:Math.floor(i*100/count)}}));
}
function symbolFor(rule,stats,n){
  const {thresholds}=rule;
  let index=thresholds.findLastIndex((t,i)=>i===0||(t.is_strict?n>thresholdValue(t.cfvo,stats):n>=thresholdValue(t.cfvo,stats)));
  if(rule.reverse)index=thresholds.length-1-index;
  return rule.custom?.[index]||{family:rule.family||'3TrafficLights1',index};
}
function conditionalIcon({family,index}){
  if(!Object.hasOwn(iconFamilies,family))return null;
  const count=+family[0];
  if(!Number.isInteger(index)||index<0||index>=count)return null;
  const ns='http://www.w3.org/2000/svg',svg=document.createElementNS(ns,'svg');
  const red='#d34543',yellow='#dd9e18',green='#188662',slate='#555862';
  const shade=family.endsWith('Gray')?slate:index===0?red:index===count-1?green:yellow;
  svg.setAttribute('viewBox','0 0 20 20');
  svg.setAttribute('aria-label',iconFamilies[family]+' · '+(index+1)+' of '+count);
  svg.setAttribute('role','img');svg.dataset.family=family;svg.dataset.index=index;
  svg.classList.add('rule-icon');
  function append(tag,props){
    const node=document.createElementNS(ns,tag);
    for(const [k,v] of Object.entries(props))node.setAttribute(k,String(v));
    svg.append(node);return node;
  }
  const path=(d,props={})=>append('path',{d,fill:shade,...props});
  const circle=(fill,r=7.5,props={})=>append('circle',{cx:10,cy:10,r,fill,...props});
  const rect=(x,y,width,height,fill,props={})=>append('rect',{x,y,width,height,fill,...props});
  const stroke=color=>({fill:'none',stroke:color,'stroke-width':2.35,'stroke-linecap':'round','stroke-linejoin':'round'});
  if(family.includes('Arrows')){
    const angle=({3:[180,90,0],4:[180,135,45,0],5:[180,135,90,45,0]})[count][index];
    path('M10 1L19 10H13V19H7V10H1Z',{transform:'rotate('+angle+' 10 10)'});
  }else if(family.includes('Symbols')){
    if(family==='3Symbols')circle(shade,9);
    const ink=stroke(family==='3Symbols'?'white':shade);
    path(['M6.5 6.5L13.5 13.5M13.5 6.5L6.5 13.5','M10 5V11M10 14.7V14.8','M5 10L8.5 13.5L15.5 6.5'][index],ink);
  }else if(family==='3Triangles'){
    path(['M2 5H18L10 16Z','M3 8H17V12H3Z','M2 15H18L10 4Z'][index]);
  }else if(family==='3Flags'){
    path('M4 2V19',{...stroke(slate),'stroke-width':1.6});
    path('M4 2Q8 0 11 2T18 2V11Q14 13 11 11T4 11Z');
  }else if(family==='3Signs'){
    if(index===2)circle(shade);
    else path(index?'M10 1L19 18H1Z':'M1 6L6 1H14L19 6V14L14 19H6L1 14Z');
  }else if(family==='3Stars'){
    const border='#a57012';
    path('M10 1L12.6 6.8L19 7.5L14.3 12L15.5 18.5L10 15.3L4.5 18.5L5.7 12L1 7.5L7.4 6.8Z',
      {fill:index===2?'#f8bb35':'#fffbef',stroke:border,'stroke-width':1.15,'stroke-linejoin':'round'});
    if(index===1)path('M10 1L7.4 6.8L1 7.5L5.7 12L4.5 18.5L10 15.3Z',{fill:'#f8bb35'});
  }else if(family.endsWith('Rating')){
    const dx=18/count;
    for(let j=0;j<count;j++){
      const h=(j+1)*16/count;
      rect(1+j*dx,18-h,dx-1,h,j<=index?slate:'#d7d6dc');
    }
  }else if(family==='5Quarters'){
    circle(index===4?slate:'#ffffff',8,{stroke:slate,'stroke-width':1.6});
    if(index>0&&index<4)path('M10 10V2A8 8 0 '+(index===3?1:0)+' 1 '+['','18 10','10 18','2 10'][index]+'Z',{fill:slate});
  }else if(family==='5Boxes'){
    const cells=[[2,2],[10,2],[10,10],[2,10]];
    for(const [j,[x,y]] of cells.entries())rect(x,y,8,8,j<index?slate:'#ffffff',{stroke:slate,'stroke-width':1});
  }else{
    const framed=family==='3TrafficLights2';
    if(framed)rect(1,1,18,18,'#2f3036',{rx:2});
    const fill=family==='4RedToBlack'?['#242027','#6c3031','#ab393a','#ef4440'][index]:
      family==='4TrafficLights'?['#292c35',red,yellow,green][index]:shade;
    circle(fill,framed?6.5:7.5,{stroke:framed?'#ffffff99':'#00000035','stroke-width':.85});
  }
  return svg;
}
