"use strict";
// Keep the ledger clear of charts, controls and preset formulas in the output
// range. The check at the bottom is an ordinary Excel formula.
function weekendWorkbook(){
  const s=sheet('Tickets',[]);
  const ink='#241622',claret='#5d1432',red='#b81337',cream='#fffaf0',gold='#ffd388',
    linen='#f8e9de',rose='#f6cebf',muted='#724355',white='#ffffff';
  const widths=[64,63,78,69,68,14,120,100,100,105];
  const heights=[43,40,40,40,40,40,40,45,9,36,35,35,35];
  Object.assign(s,{hideGrid:true,merges:[],tabColor:red,
    widths:Object.fromEntries(widths.entries()),heights:Object.fromEntries(heights.entries()),
    print:{paper:'A4',fit:'page',orientation:'landscape',headings:false,grid:false},
    page:{areas:[[0,0,9,12]],horizontalCentered:true,verticalCentered:true}});
  const base={font:'Arial',color:ink,size:15,align:'center'};
  const left={align:'left',indent:1},number={numFmt:'#,##0'};
  const label={bg:claret,color:cream,bold:true,size:13},dark={...label,bg:ink,color:gold};
  const hot={...label,bg:red,color:white},result={...number,bg:rose,color:claret,bold:true};
  function cell(n,l,value,style,r=l){
    if(l!==r)s.merges.push([l,n-1,r,n-1]);
    for(let x=l;x<=r;x++)s.styles[ref(x,n-1)]={...base,...style};
    if(value!=null)put(s,l,n-1,String(value));
  }
  const ledger=[['Opera',180,245,150],['Regal',160,275,130],['Bijou',105,135,120],
    ['Opera',125,150,115],['Loft',120,'=B6+15',105],['Regal',100,115,75]];
  ['Venue','Friday','Saturday','Sunday','Total'].forEach((v,i)=>cell(1,i,v,{...i===4?hot:label,size:12}));
  for(const [i,row] of ledger.entries()){
    const bg=i%2?linen:cream;
    row.forEach((v,x)=>cell(i+2,x,v,x?{...number,bg}:{bg,size:13,bold:true}));
    cell(i+2,4,null,{...result,bg:i%2?rose:'#ffddd1'});
  }
  cell(8,0,'Daily',label);
  for(let x=1;x<5;x++)cell(8,x,null,{...number,...x<4?label:hot,size:15});
  cell(1,6,'Weekend',{...hot,...left,size:22},7);
  cell(1,8,'THE VELVET SPUR',{...dark,size:12},9);
  cell(2,6,'TICKETS SOLD',{...dark,...left},7);
  cell(2,8,'=SUM(B2:D7)',{...number,...dark,color:cream,size:24},9);
  ['Venue','Friday','Saturday','Sunday'].forEach((v,i)=>cell(3,i+6,v,i?label:{...label,...left}));
  const venues=['Opera','Regal','Bijou','Loft'];
  for(const [i,venue] of venues.entries()){
    const n=i+4,bg=i%2?linen:cream;
    cell(n,6,venue,{...left,bg,bold:true});
    for(const [k,c] of ['B','C','D'].entries())
      cell(n,k+7,'=SUMIF($A$2:$A$7,$G'+n+','+c+'$2:'+c+'$7)',{...number,bg,color:k===1?claret:ink,bold:k===1});
  }
  s.rules=[{range:[8,3,8,6],rule:{type:'DataBar',min:{Num:0},max:'Max',minLength:0,maxLength:96,
    positive_color:gold,negative_color:red,show_value:true,is_gradient:false}}];
  cell(8,6,'SATURDAY LEAD',{...dark,...left},7);
  cell(8,8,'=INDEX(G4:G7,MATCH(MAX(I4:I7),I4:I7,0))',{...dark,bg:red,color:white,size:18},9);
  const tests=ledger.map((_,i)=>'E'+(i+2)+'=SUM(B'+(i+2)+':D'+(i+2)+')');
  for(const c of 'BCD')tests.push(c+'8=SUM('+c+'2:'+c+'7)');
  const check='=IF(COUNT(E2:E8,B8:D8)=0,"Fill the totals",IF(COUNT(E2:E8,B8:D8)<10,"Totals in progress",'+
    'IF(AND(E8=I2,'+tests.join(',')+'),"All totals match","Check your totals")))';
  cell(10,0,check,{...dark,...left,size:16},4);
  cell(10,6,'Compare the venues',{...dark,...left,size:16},9);
  const actions=[
    ['01','B2:E8  →  Alt+=  or  Σ → SUM.','Undo both edits. Select A1:D7.'],
    ['02','Check E8 against tickets sold.','Press Ctrl+Q. Pick Tables → PivotTable.'],
    ['03','Set B6 to 130. Watch C6 and E8.','Use Saturday for Values. Check I4:I7.']
  ];
  actions.forEach(([id,a,b],i)=>{
    const n=i+11,help={bg:i%2?linen:cream,color:muted,...left,size:13};
    cell(n,0,id,hot);cell(n,1,a,help,4);
    cell(n,6,id,label);cell(n,7,b,help,9);
  });
  return {name:'Weekend',index:0,sheets:[s],macros:[{name:'Total weekend tickets',source:TICKET_SALES_MACRO}]};
}
