'use strict';
// This example is intentionally out of balance. The register is an
// independent ticketing snapshot. The formula scan uses neither these
// amounts nor an answer key to infer the three missing or altered formulas.
function continuityWorkbook(){
  const s=sheet('Shows',[]),ink='#25141f',wine='#66172e',plum='#471528',red='#b6173b',
    gold='#ffd582',paper='#fffcf4',linen='#f9ecdb',muted='#784b52',mint='#c2e9d8',white='#fffdfa';
  const widths=[18,100,150,78,90,105,106,102,16,142,142,18];
  const heights=[43,23,10,25,43,10,29,27,...Array(12).fill(26),10,32];
  Object.assign(s,{widths:Object.fromEntries(widths.entries()),heights:Object.fromEntries(heights.entries()),
    hideGrid:true,tabColor:red,merges:[],print:{paper:'A4',orientation:'landscape',fit:'page',headings:false,grid:false},
    page:{areas:[[0,0,11,21]],horizontalCentered:true,verticalCentered:true},watches:{D5:true,F5:true,J5:true}});
  const base={font:'Arial',color:ink,bg:paper,size:14,align:'center'};
  const money={numFmt:'"$"#,##0;("$"#,##0);"$0"'};
  const left={align:'left',indent:1},right={align:'right',indent:1};
  const title=(size,color=white,bg=ink)=>({size,color,bg,bold:true});
  function set(line,x,end,text,fmt){
    const y=line-1;
    if(end>x)s.merges.push([x,y,end,y]);
    for(let j=x;j<=end;j++)s.styles[ref(j,y)]={...base,...fmt};
    if(text!==null)put(s,x,y,String(text));
  }
  for(let y=0;y<heights.length;y++)for(let x=0;x<widths.length;x++)
    s.styles[ref(x,y)]={bg:y<2||y===21?ink:paper};
  set(1,1,5,'CONTINUITY',{...title(27),...left});
  set(1,6,10,'02   –   04    APR    2027',{...title(16,gold),...right});
  set(2,1,5,'THE VELVET SPUR     /     TWELVE SCREENINGS',{...title(11,gold),...left});
  set(2,6,10,'BOX OFFICE     /     SETTLEMENT   04',{...title(11),...right});
  for(const [x,end,label,formula,color,bg] of [
    [1,2,'SEATS SOLD','=SUM(D9:D20)',ink,linen],
    [3,4,'REPORTED GROSS','=SUM(F9:F20)',ink,linen],
    [5,7,'REGISTER GAP','=SUM(H9:H20)-D5',white,red],
    [9,10,'HOUSE NET','=SUM(G9:G20)',gold,plum]
  ]){
    set(4,x,end,label,title(11,paper,wine));
    set(5,x,end,formula,{...title(23,color,bg),...x===1?{numFmt:'#,##0'}:money});
  }
  set(7,1,7,'01     /     PERFORMANCE LEDGER',{...title(12),...left});
  set(7,9,10,'02     /     CHECK THE CLOSE',{...title(12),...left});
  ['Date','Screening','Seats','Price','Gross','House net','Register'].forEach((label,i)=>{
    set(8,1+i,1+i,label,{...title(12,paper,wine),...i===1?left:{}});
  });
  const shows=['Early show','Matinee','Evening','Late show'];
  const receipts=[[10,18],[16,20],[15,24],[25,24],[20,18],[22,20],[25,24],[35,24],[15,18],[12,20],[20,24],[25,24]];
  for(const [j,[qty,price]] of receipts.entries()){
    const n=9+j,bg=j%2?linen:paper;
    set(n,1,1,46479+Math.floor(j/4),{bg,format:'date',numFmt:'ddd d',color:muted});
    set(n,2,2,shows[j%4],{bg,...left});
    set(n,3,3,qty,{bg});
    set(n,4,4,price,{bg,...money});
    set(n,5,5,n===11?null:n===15?qty*price:'=D'+n+'*E'+n,{bg,...money,bold:true});
    set(n,6,6,'=ROUND(F'+n+'*(1'+(n===18?'+':'-')+'$J$9),2)',{bg,...money});
    set(n,7,7,qty*price,{bg,...money,color:wine,bold:true});
  }
  set(8,9,10,'BOOKING FEE',title(11,paper,wine));
  set(9,9,10,'0.2',{...title(17,ink,gold),numFmt:'0%'});
  set(10,9,10,'Register receipts stay fixed.',{...left,bg:linen,size:13});
  set(11,9,10,'Gross is seats times price.',{...left,bg:paper,size:13});
  set(12,9,10,'The house keeps gross less the fee.',{...left,bg:linen,size:13});
  set(13,9,10,'FIND THE EXCEPTIONS',title(11,paper,wine));
  ['Select D9:G20. Open Review.','Choose Check formula patterns.',
    'Select the three exceptions.','Review the proposed formulas.','Apply once. Check the register gap.'].forEach((text,i)=>
    set(14+i,9,10,text,{...left,size:13,bg:i%2?paper:linen}));
  set(19,9,10,'=SUMPRODUCT(--ISFORMULA(F9:G20))&" of 24 formulas"',title(13,paper,plum));
  set(20,9,10,'=IF(AND(F5=0,ABS(J5-SUM(H9:H20)*(1-J9))<0.005,SUMPRODUCT(--ISFORMULA(F9:G20))=24),"BALANCED","REVIEW NEEDED")',title(13,mint,ink));
  set(22,1,7,'USD     /     Register gap equals register receipts less reported gross.',{...title(12,paper),...left});
  set(22,9,10,'TRAINING COPY     /     04',{...title(11,gold),...right});
  return {name:'Continuity',index:0,sheets:[s]};
}
