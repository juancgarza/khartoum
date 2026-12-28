"use strict";
// A quote form and a printable admission slip share the calculation.
// The controls are ordinary Excel objects. No script runs on an edit.
function boxOfficeWorkbook(){
  const s=sheet('Ticket',[]);
  const red='#b91636',claret='#510f26',ink='#221923',muted='#72555b',cream='#fff8eb',paper='#fffdf8',
    tint='#f5e5dc',gold='#f7cc88',white='#ffffff',dim='#f1b6b3';
  const widths=[162,148,20,137,128,100,107,25,146];
  const heights=[45,45,10,26,42,26,40,28,41,33,26,32,32,32,32,39,30,33];
  Object.assign(s,{widths:Object.fromEntries(widths.entries()),heights:Object.fromEntries(heights.entries()),
    hideGrid:true,merges:[],tabColor:red,shapes:[],controls:[],
    print:{orientation:'portrait',fit:'page',grid:false,headings:false,titles:false},
    page:{areas:[[3,0,8,17]],margins:{...defaultMargins,top:.55,bottom:.55},horizontalCentered:true}});
  const money={numFmt:'"$"#,##0.00;[Red]("$"#,##0.00);"$0.00"'};
  const day={numFmt:'ddd  d mmm'},clock={numFmt:'h:mm AM/PM'};
  const base={color:ink,bg:cream,align:'left',font:'Arial',size:14};
  function row(l,r,n,v,style={}){
    if(l!==r)s.merges.push([l,n-1,r,n-1]);
    for(let x=l;x<=r;x++)s.styles[ref(x,n-1)]={...base,...style};
    if(v!=null)put(s,l,n-1,String(v));
  }
  const form=(n,v,o)=>row(0,1,n,v,o),main=(n,v,o)=>row(3,6,n,v,o),stub=(n,v,o)=>row(8,8,n,v,o);
  const label={size:11,color:muted,bold:true,indent:1};
  const stripe={...label,bg:tint,color:claret};
  const caption={...label,bg:claret,color:gold};
  const center={bold:true,align:'center',size:16};
  const total={...money,bg:ink,color:gold,bold:true,size:22,align:'center'};
  const stubLabel={align:'center',bg:claret,color:dim,size:11,bold:true};
  const stubInfo={...stubLabel,color:paper,size:16};
  const ticketField={size:17,indent:1,bold:true};
  for(let n=1;n<=18;n++)row(2,2,n,null,{bg:ink});
  form(1,'Box Office',{bg:ink,color:paper,bold:true,size:23,indent:1});
  row(0,0,2,'TOTAL DUE',{...caption,bg:red,color:paper,size:13});
  row(1,1,2,'=I16',{...total,bg:red,color:paper});
  form(3,'',{bg:ink});
  form(4,'01     /     MEETING',stripe);form(5,'',{bg:paper});
  form(6,'02     /     STAND',stripe);form(7,'',{bg:paper});
  form(8,'03     /     PARTY SIZE',stripe);
  row(0,0,9,'Guests',{indent:1,bold:true,bg:paper});
  row(1,1,9,4,{...center,size:20,bg:gold,color:claret});
  form(10,'',{bg:paper});
  form(11,'04     /     EXTRAS',stripe);
  for(const [i,item] of ['Race program','Picnic lunch','Parking pass'].entries()){
    const bg=i%2?cream:paper;
    row(0,0,12+i,item,{indent:1,bg});row(1,1,12+i,i===1?'FALSE':'TRUE',{bg,checkbox:true,align:'center'});
  }
  form(15,'One parking pass per order.',{...label,bg:tint,bold:false,size:12});
  form(16,'Groups of 6+ save 10% on seats.',{bg:claret,color:gold,bold:true,size:13,align:'center'});
  form(17,'Compare stands on the Prices tab.',{color:muted,align:'center',size:13});
  form(18,'Print for a clean ticket and receipt.',{bg:ink,color:paper,align:'center',size:13});
  s.validations=[{kind:'whole',op:'between',first:'1',second:'12',range:[1,8,1,8]}];
  function control(kind,name,n,dx,width,height,options){
    s.controls.push({kind,name,caption:'',x:0,y:n-1,dx,dy:Math.floor((heights[n-1]-height)/2),
      width,height,print:false,value:0,...options});
  }
  control('Drop','Meeting',5,10,290,30,{value:1,items:'Rates!$A$2:$A$4',link:'Rates!$G$2'});
  for(const [i,name] of ['Lawn','Rail','Club'].entries())control('Radio',name,7,10+98*i,94,26,
    {caption:name,group:'Stand',value:Number(i===1),link:'Rates!$G$3'});
  const linked={link:'$B$9',value:4,min:1,max:12,step:1,page:3};
  control('Spin','Guests',9,267,35,34,linked);
  control('Scroll','Party size',10,10,290,21,linked);
  const rate=column=>'=INDEX(Rates!'+column+'2:'+column+'4,Rates!$G$2)';
  main(1,'KHARTOUM     /     RACING CLUB',{...caption,size:14,bg:red,color:paper});
  main(2,rate('A'),{size:27,bold:true,bg:cream,indent:1,color:claret});
  main(3,'');
  row(3,4,4,'COURSE',label);row(5,6,4,'RACE DATE',label);
  row(3,4,5,rate('B'),ticketField);row(5,6,5,rate('C'),{...ticketField,...day});
  row(3,4,6,'ACCESS',label);row(5,6,6,'GATE OPENS',label);
  row(3,4,7,'=INDEX(Rates!A8:A10,Rates!G3)&" enclosure"',ticketField);
  row(5,6,7,rate('D'),{...ticketField,...clock});
  main(8,'');main(9,'');
  for(let n=1;n<=9;n++)row(7,7,n,null,{bg:claret});
  stub(1,'ADMIT',stubLabel);stub(2,'=B9',{...stubInfo,size:34,color:gold});stub(3,'',stubInfo);
  stub(4,'ENTRY',stubLabel);stub(5,'=INDEX(Rates!B8:B10,Rates!G3)',stubInfo);
  stub(6,'STAND',stubLabel);stub(7,'=INDEX(Rates!A8:A10,Rates!G3)',stubInfo);
  stub(8,'',stubInfo);stub(9,'',stubInfo);
  const shape=(kind,name,x,n,dx,dy,width,height,props)=>s.shapes.push({
    ...shapeDefaults(kind),name,x,y:n-1,dx,dy,width,height,weight:1,text:'',...props});
  shape('roundRect','Pass',3,8,17,7,437,48,{link:'Rates!$G$4',size:18,ink:paper,fill:red,gradient:{
    angle:8,scaled:false,stops:[{at:0,color:red,alpha:1},{at:1,color:claret,alpha:1}]}});
  shape('line','Perforation',7,1,12,9,1,285,{line:dim,weight:1.3,dash:'dash'});
  shape('star5','Club star',8,8,53,9,40,40,{fill:gold,alt:'Racing Club star'});
  row(3,8,10,'RECEIPT     /     USD',{...caption,bg:ink});
  const colLabel={...stripe,align:'center',indent:0};
  row(3,4,11,'ITEM',stripe);row(5,5,11,'QTY',colLabel);
  row(6,6,11,'RATE',colLabel);row(7,8,11,'AMOUNT',colLabel);
  const lines=[
    ['Admission','=B9','=INDEX(Rates!E8:E10,Rates!G3)'],
    ['Race program','=IF(B12,B9,0)','=Rates!B13'],
    ['Picnic lunch','=IF(B13,B9,0)','=Rates!B14'],
    ['Parking pass','=IF(B14,1,0)','=Rates!B15']
  ];
  for(const [i,[title,qty,price]] of lines.entries()){
    const n=12+i,bg=i%2?cream:paper;
    row(3,4,n,title,{indent:1,bg});row(5,5,n,qty,{bg,align:'center'});
    row(6,6,n,price,{...money,bg,align:'center'});
    row(7,8,n,'=F'+n+'*G'+n,{...money,bold:true,bg,align:'center'});
  }
  row(3,6,16,'=IF(B9>=6,"Total with group discount","Order total")',{...caption,bg:ink,color:white,size:15});
  row(7,7,16,'',{bg:ink});row(8,8,16,'=SUM(H12:H15)',total);
  row(3,8,17,'=IF(B9>=6,"Includes 10% off all seats.","Group discount starts at 6 guests.")',{...label,bg:paper,size:12});
  row(3,8,18,'SAMPLE TICKET     /     NOT VALID FOR ENTRY',{...stripe,align:'center',indent:0});
  const prices=sheet('Rates',[
    ['Meeting','Course','Race date','Gate opens','Rate factor','Selection','Value'],
    ['Autumn Cup','Foxglove Park','=DATE(2027,9,18)','=TIME(12,30,0)','1','Meeting','1'],
    ['The Oaks','Cedar Downs','=DATE(2027,10,10)','=TIME(11,0,0)','1.1','Stand','2'],
    ['Night Stakes','Redwood Field','=DATE(2027,11,19)','=TIME(18,0,0)','1.25','Pass','=UPPER(INDEX(A8:A10,G3))&"    /    "&Ticket!B9&IF(Ticket!B9=1," GUEST"," GUESTS")&IF(Ticket!B9>=6,"    /    GROUP","")'],
    [],[],
    ['Stand','Entry','Base rate','Full price','Seat price','Seats','Order total'],
    ...['Lawn','Rail','Club'].map((name,i)=>{
      const n=8+i;
      return [name,'Gate '+(i+1),String([38,68,119][i]),'=ROUND(C'+n+'*INDEX(E2:E4,$G$2),0)',
        '=ROUND(D'+n+'*IF(Ticket!B9>=6,0.9,1),2)','=Ticket!B9*E'+n,'=F'+n+'+SUM(Ticket!H13:H15)'];
    }),
    [],['Extra','Price'],
    ['Race program','6'],['Picnic lunch','24'],['Parking pass','18']
  ]);
  prices.hideGrid=true;prices.tabColor=gold;prices.print={...s.print,orientation:'landscape'};
  prices.widths=Object.fromEntries([152,154,128,116,114,122,255].entries());
  for(const [y,values] of prices.rows.entries()){
    for(const [x] of values.entries()){
      const title=[0,6,11].includes(y);
      const input=y!==6&&([1,2,3].includes(y)&&x===4||[1,2].includes(y)&&x===6||y>=7&&y<10&&x===2||y>=12&&x===1);
      const cash=y>=7&&y<=9&&x>=2||y>=12&&x===1;
      prices.styles[ref(x,y)]={...base,...cash?money:y>0&&y<=3&&x===2?day:y>0&&y<=3&&x===3?clock:{},bg:input?gold:y%2?paper:cream,
        align:x>=2||y>=11&&x?'center':'left',...title?{color:white,bg:claret,bold:true,align:'center'}:{}};
    }
  }
  prices.validations=[{kind:'whole',op:'between',first:'1',second:'3',range:[6,1,6,2]}];
  const chart={...sheet('Prices'),chartSheet:true,tabColor:claret,plots:[{...defaultPlot,
    title:'Same order by stand  /  USD',sheet:'Rates',l:0,t:6,r:6,d:9,fields:[0,6],kind:'bar',
    labels:true,legend:false,palette:'Blood',x:0,y:0,width:960,height:550}]};
  return {name:'Box Office',index:0,sheets:[s,chart,prices]};
}
function openBoxOffice(){loadBook(boxOfficeWorkbook());select(1,8)}
