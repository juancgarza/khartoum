'use strict';
// The totals agree. Two unrelated input errors cancel out. The signed
// ticket counts and bank lines are independent evidence and stay fixed.
function turnstileWorkbook(){
  const black='#210f1b',wine='#60162d',berry='#b21a3b',ink='#311322',gold='#ffda90',mint='#ade4cd',
    paper='#fffbf1',linen='#f6ebda',teal='#115449',white='#fffaf3';
  const left={align:'left',indent:1},right={align:'right',indent:1},money={numFmt:'"$"#,##0;("$"#,##0);"$0"'};
  const title=(size,bg=black,color=white)=>({size,bg,color,bold:true});
  const ticket=sheet('Box',[]),bank=sheet('Bank',[]);
  function line(s,n,x,end,value,fmt){
    if(end>x)s.merges.push([x,n-1,end,n-1]);
    for(let j=x;j<=end;j++)s.styles[ref(j,n-1)]={font:'Arial',size:14,color:ink,align:'center',...fmt};
    put(s,x,n-1,String(value));
  }
  function setup(s,table,widths,headings,rows,tag,part){
    const heights=[46,24,12,25,42,12,30,28,...Array(rows).fill(28),10,31,29,11,31];
    const end=widths.length-2;
    Object.assign(s,{widths:Object.fromEntries(widths.entries()),heights:Object.fromEntries(heights.entries()),
      hideGrid:true,merges:[],tabColor:s===ticket?berry:teal,
      print:{paper:'A4',orientation:'landscape',fit:'page',headings:false,grid:false},
      page:{areas:[[0,0,end+1,heights.length-1]],horizontalCentered:true,verticalCentered:true}});
    for(let y=0;y<heights.length;y++)for(let x=0;x<=end+1;x++)s.styles[ref(x,y)]={bg:y<2||y===heights.length-1?black:paper};
    line(s,1,1,4,'TURNSTILE',{...title(27),...left});
    line(s,1,5,end,tag,{...title(16,black,gold),...right});
    line(s,2,1,4,'THE VELVET SPUR     /     18 APR 2027',{...title(11,black,gold),...left});
    line(s,2,5,end,'EVENING SETTLEMENT     /     '+part+' OF 02',{...title(11),...right});
    line(s,heights.length,1,4,'TWO VENUES     /     TEN RECEIPTS',{...title(12),...left});
    line(s,heights.length,5,end,'TRAINING COPY     /     USD',{...title(12,black,gold),...right});
    headings.forEach((name,i)=>line(s,8,1+i,1+i,name,title(13,s===ticket?wine:teal)));
    s.tables=[{name:table,header:true,totals:false,style:'TableStyleMedium3',stripes:true,range:[1,7,end,7+rows],
      columns:headings.map(name=>({name}))}];
  }
  setup(ticket,'Bookings',[18,120,100,99,92,110,118,104,92,122,18],
    ['Venue','Receipt','Entered','Rate','Gross','Deposited','Gap','Signed','Control'],10,'BOX OFFICE     /     RECONCILIATION','01');
  setup(bank,'Settled',[18,144,130,121,145,135,140,142,18],
    ['Venue','Receipt','Part','Paid','Terminal','Posted','Ref'],11,'BANK DEPOSITS','02');
  for(const [x,end,caption,formula,bg,color,isAmount] of [
    [1,2,'SEATS','=SUM(D9:D18)',linen,ink,false],[3,4,'TICKET SALES','=SUM(F9:F18)',linen,ink,true],
    [5,6,'NET GAP','=SUM(H9:H18)',black,mint,true],[7,9,'SUM OF ABSOLUTE GAPS','=SUMPRODUCT(ABS(H9:H18))',berry,white,true]
  ]){
    line(ticket,4,x,end,caption,title(11,wine));
    line(ticket,5,x,end,formula,{...title(23,bg,color),...(isAmount?money:{})});
  }
  line(ticket,7,1,5,'01    /    RECEIPTS     ·     SALES DESK',{...title(12),...left});
  line(ticket,7,6,9,'02    /    BANK    +    SIGNED STUBS',{...title(12,teal),...left});
  const signed=[12,25,16,18,21,28,18,31,22,15],prices=[18,20,24,24,22,16,24,21,22,30];
  const venue=j=>j<5?'Arcade':'Rialto',receipt=j=>101+j%5;
  for(let j=0;j<signed.length;j++){
    const n=9+j,bg=j%2?linen:paper;
    const fields=[venue(j),receipt(j),n===12?14:n===15?22:signed[j],prices[j],
      '=D'+n+'*E'+n,'=SUMIFS(Settled[Paid],Settled[Venue],B'+n+',Settled[Receipt],C'+n+')',
      '=ROUND(F'+n+'-G'+n+',2)',signed[j],'=IF(AND(D'+n+'=I'+n+',H'+n+'=0),"OK","REVIEW")'];
    fields.forEach((value,k)=>line(ticket,n,k+1,k+1,value,{
      bg,...(k===0?left:{}),...(k>=3&&k<=6?money:{}),...(k===2?{bg:gold,bold:true}:{}),
      ...(k===5||k===7?{color:teal,bold:true}:{}),...(k===6||k===8?{color:wine,bold:true}:{})
    }));
  }
  ticket.watches={D5:true,F5:true,H5:true};
  ticket.validations=[{kind:'whole',range:[3,8,3,17],op:'between',first:'0',second:'500',allowBlank:false}];
  line(ticket,20,1,9,'A zero net gap can hide offsetting errors. Match both Receipt and Venue before comparing Gross with Paid.',{...title(14,linen,wine),...left});
  line(ticket,21,1,9,'Review → Reconcile tables. Group the split payments. Check each entry in gold against the signed count in column I.',{bg:paper,...left,size:13});
  for(const [x,end,label,value] of [[1,2,'DEPOSITS','=COUNT(E9:E19)'],[3,4,'PAID TO HOUSE','=SUM(E9:E19)'],[5,7,'SPLIT RECEIPT','ARCADE   /   103']]){
    line(bank,4,x,end,label,title(11,teal));
    line(bank,5,x,end,value,{...title(22,x===5?black:linen,x===5?mint:ink),...(x===3?money:{})});
  }
  line(bank,7,1,7,'BANK EXPORT     /     POSTED IN TERMINAL ORDER',{...title(12),...left});
  const lines=[[5,448],[0,216],[1,500],[2,200],[7,651],[6,432],[8,484],[3,432],[2,184],[4,462],[9,450]];
  for(const [k,[j,paid]] of lines.entries()){
    const n=9+k,bg=j===2?'#daf2e8':k%2?linen:paper;
    const fields=[venue(j),receipt(j),j===2?(paid===200?1:2):1,paid,j<5?'A–03':'R–01',
      (18*60+7+k*23)/1440,'TS–'+(801+k)];
    fields.forEach((v,i)=>line(bank,n,1+i,1+i,v,{bg,...(i===0?left:{}),...(i===3?{...money,bold:true,color:teal}:{}),
      ...(i===5?{format:'time',numFmt:'hh:mm'}:{})}));
  }
  line(bank,21,1,7,'Receipt 103 at Arcade settled in two parts. The deposits of $200 and $184 belong to one sale.',{...title(14,linen,teal),...left});
  line(bank,22,1,7,'The two venues use the same receipt numbers. Grouping by receipt alone combines unrelated sales.',{bg:paper,...left,size:13});
  return {name:'Turnstile',index:0,sheets:[ticket,bank]};
}
