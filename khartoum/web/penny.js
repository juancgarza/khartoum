'use strict';
// A merchant charges three individual fees on separate tickets. Only
// the receipt total is an independent observation. Leave F8:F12 empty
// so the operator can review a new table column without overwriting it.
function pennyWorkbook(){
  const night='#210f1b',wine='#68122f',red='#aa183c',ink='#361521',green='#12594a',
    mint='#baf1d8',amber='#ffdc96',linen='#f6ecdc',paper='#fffaf0',white='#fffdf8';
  const left={align:'left',indent:1},right={align:'right',indent:1};
  const money={numFmt:'"$"0.00;("$"0.00);"$0.00"'},head=(size,bg=night,color=white)=>({size,bg,color,bold:true});
  const widths=[18,137,111,97,120,120,20,214,131,18];
  const heights=[46,23,12,26,44,13,23,30,31,31,31,33,12,29,28,28,14,31];
  const s=sheet('Tickets',[]);
  Object.assign(s,{widths:Object.fromEntries(widths.entries()),heights:Object.fromEntries(heights.entries()),
    hideGrid:true,merges:[],tabColor:red,print:{paper:'A4',orientation:'landscape',fit:'page',grid:false,headings:false},
    page:{areas:[[0,0,9,17]],horizontalCentered:true,verticalCentered:true}});
  for(let y=0;y<heights.length;y++)for(let x=0;x<widths.length;x++)s.styles[ref(x,y)]={bg:y<2||y===17?night:paper};
  function line(row,x,end,text,style){
    const y=row-1;
    if(x<end)s.merges.push([x,y,end,y]);
    for(let j=x;j<=end;j++)s.styles[ref(j,y)]={font:'Arial',size:14,align:'center',color:ink,...style};
    put(s,x,y,String(text));
  }
  line(1,1,4,'PENNY',{...head(27),...left});
  line(1,5,8,'THE VELVET SPUR     /     TICKET FEES',{...head(15,night,amber),...right});
  line(2,1,4,'THREE RECEIPTS     /     ONE CENT TO FIND',{...head(11,night,amber),...left});
  line(2,5,8,'18 APR 2027     /     EVENING SHOW',{...head(11),...right});
  for(const [x,end,title,value,bg,fg] of [
    [1,2,'ROUND EACH LINE','=ROUND(SUMPRODUCT(ROUND(Charges[Fee],2)),2)',green,mint],
    [3,5,'ROUND ONCE AT THE END','=ROUND(SUM(Charges[Fee]),2)',wine,white],
    [7,7,'POSTED TOTAL','2.49',amber,night],
    [8,8,'GAP','=ROUND(H5-D5,2)',night,amber]
  ]){
    line(4,x,end,title,head(11,bg,fg));
    line(5,x,end,value,{...head(25,bg,fg),...money});
  }
  line(7,1,4,'01     /     THE TICKET COUNTER',{...head(12,paper,wine),...left});
  line(7,5,5,'PREVIEW',head(10,paper,green));
  line(7,7,8,'02     /     CHECK THE PAYOUT',{...head(12,paper,wine),...left});
  const headings=['Receipt','Price','Rate','Fee'];
  headings.forEach((v,i)=>line(8,i+1,i+1,v,head(13,wine)));
  s.tables=[{name:'Charges',header:true,totals:true,range:[1,7,4,11],stripes:true,style:'TableStyleMedium3',
    columns:headings.map(name=>({name,...(name==='Fee'?{formula:'=[@Price]*[@Rate]',total:'sum'}:
      name==='Price'?{total:'sum'}:name==='Receipt'?{label:'Total'}:{})}))}];
  for(let j=0;j<3;j++){
    const bg=j===1?linen:white,n=9+j;
    line(n,1,1,'VS–'+(481+j),{bg,...left});
    line(n,2,2,10,{bg,...money});
    line(n,3,3,'0.0825',{bg,numFmt:'0.00%'});
    line(n,4,4,'=[@Price]*[@Rate]',{bg,...money,bold:true,color:wine});
  }
  line(12,1,1,'Total',{...head(14,night),...left});
  for(const j of [2,4])line(12,j,j,'=SUBTOTAL(109,Charges['+headings[j-1]+'])',{...head(14,night),...money});
  s.styles.D12={bg:night};
  for(let n=8;n<=12;n++)s.styles['F'+n]={bg:n===8||n===12?green:n===10?'#d9f2e6':'#ecf9f2',
    bold:true,align:'center',color:n===8||n===12?white:green,format:'currency',decimals:2};
  line(8,7,8,'BEFORE  /  AFTER',head(12,green));
  for(const [j,[label,value,format]] of [
    ['First fee, unrounded','=E9',{numFmt:'"$"0.000'}],
    ['New column total','=IF(COUNT(F9:F11)=3,ROUND(SUM(F9:F11),2),"Pending")',money],
    ['Still to explain','=ROUND(H5-IF(ISNUMBER(I10),I10,D5),2)',money],
    ['Ledger check','=IF(I11=0,"MATCH","REVIEW")',{}]
  ].entries()){
    const style=j===3?head(14,night,amber):{bg:j===1?linen:white};
    line(9+j,7,7,label,{...style,...left});
    line(9+j,8,8,value,{...style,...format,bold:true});
  }
  s.rules=[{range:[8,11,8,11],rule:{type:'Formula',formula:'I11=0',format:{font:{color:mint}}}}];
  line(14,1,8,'The register rounded each receipt. The worksheet added the full amounts first.',{...head(14,linen,wine),...left});
  line(15,1,8,'Select E9:E11 and choose Review → Check rounding. Enter H5 as the recorded total and compare.',{bg:paper,...left,size:13});
  line(16,1,8,'Preview a rounded column, run the checks, then apply. Undo restores the original fees and the one-cent gap.',{bg:paper,...left,size:13});
  line(18,1,4,'TICKET DESK     /     03 RECEIPTS',{...head(11),...left});
  line(18,5,8,'TRAINING COPY     /     USD',{...head(11,night,amber),...right});
  return {name:'Penny',index:0,sheets:[s]};
}
