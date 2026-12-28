'use strict';
// Guest services needs the paid list in seat order. One printed stub,
// a blank-looking formula and an empty merge must stay in the old block.
// Money and attendance are independently counted in the original ledger.
function standbyWorkbook(){
  const list=sheet('Standby',[]),orders=sheet('Orders',[]);
  const ink='#18152b',night='#251633',paper='#fff9ec',cream='#f7edd8',rose='#a52340',blush='#ffdecf',
    green='#0b463f',mint='#c3f4dc',gold='#ffcc70',white='#fffef9',fade='#ebf7eb';
  const tag=(bg=night,color=paper,size=12)=>({bg,color,size,bold:true});
  const left={align:'left',indent:1},right={align:'right',indent:1},money={numFmt:'"$"#,##0'};
  const cell=(s,x,row,text,style={},end=x)=>{
    if(end!==x)s.merges.push([x,row-1,end,row-1]);
    for(let col=x;col<=end;col++)
      s.styles[ref(col,row-1)]={bg:paper,font:'Arial',size:13,color:ink,align:'center',...style};
    if(text!=='')put(s,x,row-1,String(text));
  };
  for(const s of [list,orders]){
    const main=s===list;
    const widths=main?[92,128,74,104,22,92,128,74,104]:[92,128,74,104,92,18,136,174];
    const heights=main?[46,23,48,12,27,30,32,32,32,32,32,32,34,12,29,29,26]:
      [46,23,14,34,32,32,32,32,32,32,32,32,32,32,13,29,26];
    Object.assign(s,{merges:[],hideGrid:true,tabColor:main?rose:green,
      widths:Object.fromEntries(widths.entries()),heights:Object.fromEntries(heights.entries()),
      print:{paper:'A4',orientation:'landscape',fit:'page',grid:false,headings:false},
      page:{areas:[[0,0,widths.length-1,16]],horizontalCentered:true,verticalCentered:true}});
    for(let y=0;y<heights.length;y++)for(let x=0;x<widths.length;x++)s.styles[ref(x,y)]={bg:paper};
    cell(s,0,1,main?'STANDBY':'WILL CALL',{...tag(night,white,25),...left},3);
    cell(s,4,1,'THE VELVET SPUR    /    SCREEN 02',{...tag(night,gold,14),...right},widths.length-1);
    cell(s,0,2,main?'01    /    GUEST SERVICES':'02    /    TICKET ORDERS',{...tag(night,gold,11),...left},3);
    cell(s,4,2,'NIGHT SHOW    /    FRIDAY    /    USD',{...tag(night,paper,11),...right},widths.length-1);
    cell(s,0,17,'BOX OFFICE    /    TRAINING COPY',{...tag(night,paper,11),...left},3);
    cell(s,4,17,'SEATING LIST    /    0624',{...tag(night,gold,11),...right},widths.length-1);
  }
  for(const [x,label,content] of [[0,'Parties','=COUNTIF(Orders!E6:E14,"Paid")'],[2,'Seats','=SUMIF(Orders!E6:E14,"Paid",Orders!C6:C14)'],
    [5,'Counter','=SUMIF(Orders!E6:E14,"Paid",Orders!D6:D14)'],[7,'List','=SUM(INDEX(A7#,0,4))']]){
    cell(list,x,3,label,tag(x===7?green:cream,x===7?mint:ink,14));
    cell(list,x+1,3,content,{...tag(x===7?green:cream,x===7?white:rose,18),...(x>=5?money:{})});
  }
  cell(list,0,5,'KEEP    /    ORIGINAL STUBS',tag(rose,white),3);
  cell(list,5,5,'PRINT    /    PAID PARTIES BY SEAT',tag(green,mint),8);
  for(const [i,label] of ['Seat','Party','Seats','Gross'].entries()){
    cell(list,i,6,label,tag(cream,rose));
    cell(list,i+5,6,label,tag(cream,green));
    cell(orders,i,5,label,tag(night,gold));
    for(let row=7;row<=12;row++){
      cell(list,i,row,'',{bg:row%2?white:cream});
      cell(list,i+5,row,'',{bg:row%2?white:fade,bold:i===0||i===3,color:green,...(i===3?money:{})});
    }
  }
  cell(list,0,7,'=SORT(FILTER(Orders!A6:D14,Orders!E6:E14="Paid"),1)',tag(blush,rose,13));
  cell(list,1,9,'Already printed',tag(blush,rose));
  cell(list,3,10,'=""',tag(blush,rose));
  cell(list,2,11,'',tag(blush,rose),3);
  cell(list,0,13,'COUNTER SLIP     /     6 PARTIES     /     18 SEATS     /     $432',tag(cream,rose,11),3);
  cell(list,5,13,'=IFERROR(IF(AND(I3=G3,Orders!H7=B3,Orders!H9=D3),"READY TO PRINT","CHECK THE LIST"),"ON HOLD")',tag(green,white,13),8);
  cell(list,0,15,'Keep the printed stub, empty formula and merge. Use Audit → Inspect spill on A7 and choose Move formula.',{...left,bold:true},8);
  cell(list,0,16,'Preview F7. Check that I3 reaches 432 before moving. Undo to restore the original list.',left,8);
  cell(orders,0,4,'COUNTER RECORD    /    $24 PER SEAT',tag(rose,white),4);
  cell(orders,4,5,'Status',tag(night,gold));
  const sales=[
    ['E12','García',4],['B07','Ortega',2,'Held'],['A02','Pérez',1],['D10','Santos',2],
    ['C06','Reyes',5],['H01','Mora',1,'Voided'],['A08','Vega',3],['F04','Ruiz',2,'Held'],['G02','León',3]
  ];
  for(const [j,[seat,party,seats,status='Paid']] of sales.entries()){
    const row=j+6,bg=j%2?cream:white;
    cell(orders,0,row,seat,{bg,bold:true});
    cell(orders,1,row,party,{bg,...left});
    cell(orders,2,row,seats,{bg});
    cell(orders,3,row,'=C'+row+'*$H$5',{bg,...money});
    cell(orders,4,row,status,tag(status==='Paid'?fade:cream,status==='Paid'?green:rose));
  }
  cell(orders,6,4,'PRINT LIST CHECK',tag(green,mint),7);
  for(const [row,label,value] of [[5,'Ticket price',24],[7,'Listed parties','=ROWS(Standby!A7#)'],[9,'Listed seats','=SUM(INDEX(Standby!$A$7#,0,3))']]){
    cell(orders,6,row,label,tag(cream,ink,13));
    cell(orders,7,row,value,{...tag(fade,green,16),...(row===5?money:{})});
  }
  cell(orders,6,11,'Only paid parties go on the list.',{size:13,bold:true},7);
  cell(orders,6,12,'The counter includes no held seats.',{size:13},7);
  cell(orders,0,16,'The price comes from H5. Party and seat counts above follow the first formula on Standby.',left,7);
  return {name:'Standby',index:0,sheets:[list,orders]};
}
