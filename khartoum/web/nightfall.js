'use strict';
// Two independently calculable dispatch sheets. The newer lab booking
// replaces a formula with a five-day commitment. The pickup hour is separate.
function nightfallWorkbook(earlier=false){
  const s=sheet('Dispatch',[]),ink='#251421',wine='#71112f',rose='#a01e43',paper='#fff8ea',
    gold='#ffd27c',cream='#f2e6d1',mint='#cbf6df',green='#10463d',white='#fffef9';
  const widths=[104,166,122,150,293],heights=[47,24,12,29,54,14,29,41,41,41,13,6,26,43,16,32,29,27];
  const stamp='ddd, mmm d yyyy   hh:mm',left={align:'left',indent:1},right={align:'right',indent:1};
  const tag=(bg,color=white,size=12)=>({bg,color,size,bold:true});
  Object.assign(s,{merges:[],hideGrid:true,tabColor:wine,widths:Object.fromEntries(widths.entries()),
    heights:Object.fromEntries(heights.entries()),print:{paper:'A4',orientation:'landscape',fit:'page',grid:false,headings:false},
    page:{areas:[[0,0,4,17]],horizontalCentered:true,verticalCentered:true}});
  const block=(row,x,end,value,style)=>{
    if(x!==end)s.merges.push([x,row-1,end,row-1]);
    for(let col=x;col<=end;col++)s.styles[ref(col,row-1)]={font:'Arial',size:13,align:'center',color:ink,bg:paper,...style};
    if(value!=='')put(s,x,row-1,String(value));
  };
  for(let y=0;y<heights.length;y++)for(let x=0;x<5;x++)s.styles[ref(x,y)]={bg:paper};
  block(1,0,1,'NIGHTFALL',{...tag(ink,white,26),...left});
  block(1,2,4,'THE VELVET SPUR    /    FILM LAB',{...tag(ink,gold,15),...right});
  block(2,0,1,earlier?'01    /    EARLIER BOOKING':'02    /    CURRENT BOOKING',{...tag(ink,gold,11),...left});
  block(2,2,4,'DISPATCH LOG     •     REEL 07     •     LOCAL TIME',{...tag(ink,white,11),...right});
  for(const [x,end,heading,f,bg] of [
    [0,1,'Lab start','=DATE(2026,12,28)',wine],[2,3,'Deadline','=DATE(2027,1,2)+TIME(6,0,0)',green],
    [4,4,'Ready for pickup','=A5+C9+C10/24',rose]
  ]){
    block(4,x,end,heading,tag(bg,paper,14));
    block(5,x,end,f,{...tag(bg,white,17),numFmt:stamp});
  }
  block(7,0,0,'STEP',tag(ink,gold,11));
  block(7,1,1,'BOOKING',{...tag(ink,gold,11),...left});
  block(7,2,2,'VALUE',tag(ink,gold,11));
  block(7,3,4,'PRODUCTION NOTES',{...tag(ink,gold,11),...left});
  for(const [row,label,value,note,mask] of [
    [8,'Lab passes',earlier?1:2,earlier?'One pass scheduled.':'A second pass was requested.','0'],
    [9,'Lab days',earlier?'=C8*2':5,earlier?'The standard booking allows two days per pass.':'The lab confirmed a fixed five-day booking.','0'],
    [10,'Courier hour',earlier?6:9,'The courier offers pickup at 06:00 or 09:00.','00":00"']
  ]){
    const bg=row===9?cream:paper;
    block(row,0,0,'0'+(row-7),tag(bg,wine,12));
    block(row,1,1,label,{...tag(bg,ink,14),...left});
    block(row,2,2,value,{...tag(row===9?wine:gold,row===9?white:ink,19),numFmt:mask});
    block(row,3,4,note,{bg,...left});
  }
  for(const [x,end,label,f,bg] of [
    [0,1,'Planned hours','=ROUND((E5-A5)*24,6)',cream],
    [2,3,'Available hours','=ROUND((C5-A5)*24,6)',mint],
    [4,4,'Hours late','=MAX(0,A14-C14)',earlier?mint:'#ffdfd2']
  ]){
    block(13,x,end,label,tag(bg,ink,13));block(14,x,end,f,tag(bg,x===4?rose:ink,23));
  }
  block(16,0,4,'=IF(E14=0,"On time. The reel is ready by the deadline.","Late pickup. Can the courier collect earlier without changing the lab booking?")',
    {...tag(green,white,14),...left});
  block(17,0,4,earlier?'Select this file as the baseline for the current booking.':
    'Select E5 and choose Review → Explain a change. Compare with the earlier Nightfall booking.',{...left,size:13});
  block(18,0,1,'DELIVERY    /    TRAINING COPY',{...tag(ink,white,11),...left});
  block(18,2,4,'DEADLINE    /    JAN 02 2027    /    06:00',{...tag(ink,gold,11),...right});
  s.validations=[{kind:'whole',range:[2,7,2,7],op:'between',first:'1',second:'6',allowBlank:false},
    {kind:'list',range:[2,9,2,9],options:['6','9'],allowBlank:false}];
  s.rules=[{range:[4,13,4,13],rule:{type:'Formula',formula:'E14=0',format:{font:{color:green}}}}];
  return {name:earlier?'Nightfall-Earlier':'Nightfall',index:0,sheets:[s]};
}
function nightfallComparison(address,intent){
  return {address,intent,baselineFile:changeBaselineFile(nightfallWorkbook(true),'Nightfall-Earlier'),
    calendar:true,replacement:true,nightfall:true};
}
