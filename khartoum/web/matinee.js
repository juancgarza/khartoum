'use strict';
// One refresh uses two local tables and a seven-day generated calendar.
// The fixed opening snapshot is available before a worker starts. The
// gallery and the exported files exercise the same plans on refresh.
function matineeWorkbook(){
  const ink='#26141e',claret='#60132e',blood='#ba183b',wine='#831535',gold='#ffcf78',
    paper='#fffaf1',linen='#faecdd',pale='#f7dcd4',muted='#704354',white='#ffffff';
  const price='"$"#,##0;("$"#,##0);"-"',digits='#,##0;(#,##0);"-"';
  const base={font:'Arial',size:14,color:ink,align:'center'};
  const type=(size,color,bg)=>({font:'Arial',bold:true,size,color,bg});
  const label=type(12,paper,claret),sum=type(17,paper,ink),entry=type(26,claret,gold);
  const named=(fmt,styleName)=>({...fmt,styleName});
  const head=named(label,'Marquee'),foot=named(sum,'Settlement');
  const sheetStyle=(name,widths,tabColor)=>{
    const s=sheet(name,[]);
    Object.assign(s,{widths:Object.fromEntries(widths.entries()),heights:{},merges:[],tabColor,hideGrid:true,
      print:{paper:'A4',fit:'page',orientation:'landscape',headings:false,grid:false},
      page:{horizontalCentered:true,verticalCentered:true}});
    return s;
  };
  function block(s,line,x,v,style,end=x){
    if(x!==end)s.merges.push([x,line-1,end,line-1]);
    for(let j=x;j<=end;j++)s.styles[ref(j,line-1)]={...base,...style};
    if(v!=null)put(s,x,line-1,String(v));
  }
  function table(s,name,left,top,right,last,queryName){
    const t={name,header:true,totals:false,style:'TableStyleMedium3',stripes:true,range:[left,top-1,right,last-1],
      columns:s.rows[top-1].slice(left,right+1).map(name=>({name}))};
    if(queryName)t.queryName=queryName;
    (s.tables??=[]).push(t);return t;
  }
  const dashboard=sheetStyle('Matinee',[20,104,121,93,108,114,18,105,102,103,20],blood);
  const orders=sheetStyle('Orders',[128,114,112,108,110,118],gold);
  const daily=sheetStyle('Daily',[128,154,111,110,126],wine);
  const dates=seq(7).map(i=>'2027-01-'+String(i+4).padStart(2,'0'));
  const days=['Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday'];
  const tickets=[
    [[3,18],[2,24],[1,30]],[[1,18],[4,24],[8,30]],[],[[5,18],[3,24],[2,30]],
    [[6,18],[2,24],[5,30],[8,24]],[[9,24],[8,30],[4,18],[3,24],[7,30]],[[4,30],[6,24],[3,18],[1,24]]
  ];
  const ledger=(s,headers,values,formats)=>{
    s.freezeRows=1;s.heights[0]=35;
    headers.forEach((title,i)=>block(s,1,i,title,head));
    values.forEach((row,i)=>{
      s.heights[i+1]=28;
      row.forEach((v,x)=>block(s,i+2,x,v,{bg:i%2?linen:paper,...formats[x]}));
    });
    s.page.areas=[[0,0,headers.length-1,values.length]];
  };
  const date={format:'date',numFmt:'mmm d, yyyy'},money={numFmt:price};
  let receipt=1000;
  const rows=tickets.flatMap((list,i)=>list.map(([n,p])=>[
    dates[i],p===18?'Gallery':p===24?'Circle':'Stalls',n,p,n*p,'VS-'+(++receipt)
  ]));
  ledger(orders,['Date','Section','Seats','Price','Gross','Receipt'],rows,[date,{}, {},money,money,{}]);
  const sales=table(orders,'BoxOffice',0,1,5,rows.length+1);
  const gross='=[@Seats]*[@Price]';
  sales.columns[4].formula=gross;
  for(let y=1;y<=rows.length;y++)put(orders,4,y,gross);
  orders.validations=[{kind:'whole',range:[2,1,2,rows.length],op:'between',first:'1',second:'12',allowBlank:false}];
  const calendar=tickets.map((list,i)=>[dates[i],days[i],list.length,
    list.length?list.reduce((n,[v])=>n+v,0):null,list.length?list.reduce((n,[v,p])=>n+v*p,0):null]);
  ledger(daily,['Date','Day','Orders','Tickets','Gross'],calendar,[date,{}, {},{},money]);
  table(daily,'OpeningWeek',0,1,4,8,'Opening week');
  const transforms=[
    {name:'Admissions',plan:{source:{kind:'range',ref:'BoxOffice[#All]'},steps:[
      {op:'type',mode:'date',fields:['Date']},
      {op:'parameter',fields:['Seats'],mode:'ge',args:['Minimum'],count:0,other:{kind:'range',ref:'GroupSize[#All]'}}
    ]}},
    {name:'Opening week',plan:{source:{kind:'series',series:'dates',name:'Date',start:46391,count:7,delta:1},steps:[
      {op:'date',mode:'DayOfWeekName',count:0,fields:['Date'],labels:['Day']},
      {op:'joinSummary',mode:'left',fields:['Date'],args:['','Date','rows','Date','sum','Seats','sum','Gross'],
        labels:['Orders','Tickets','Gross'],other:{kind:'connection',name:'Admissions'}}
    ]}}
  ];
  const s=dashboard,putBox=(...args)=>block(s,...args),left={align:'left',indent:1};
  const heights=[50,28,12,26,48,12,30,28,34,34,34,34,34,34,34,38,13,30];
  s.page.areas=[[0,0,10,heights.length-1]];
  for(const [y,h] of heights.entries()){
    s.heights[y]=h;
    for(let x=0;x<11;x++)s.styles[ref(x,y)]={bg:y<2||y===17?ink:paper};
  }
  putBox(1,1,'MATINÉE',{...type(28,paper,ink),...left},4);
  putBox(1,5,'4 – 10   JAN   2027',{...type(16,gold,ink),align:'right',indent:1},9);
  putBox(2,1,'THE VELVET SPUR     /     OPENING WEEK',{...type(11,gold,ink),...left},5);
  putBox(2,7,'BOX OFFICE     /     REPORT  01',{...type(11,paper,ink),align:'right',indent:1},9);
  putBox(4,1,'Minimum',head);putBox(5,1,'1',named(entry,'Edit here'));
  table(s,'GroupSize',1,4,1,5).filterButtons=false;
  s.validations=[{kind:'whole',range:[1,4,1,4],op:'between',first:'1',second:'12',allowBlank:false,
    errorTitle:'Party size',error:'Enter a whole number from 1 to 12.'}];
  const banner=type(25,claret,pale);
  putBox(4,2,'TICKETS SOLD',head,3);putBox(5,2,'=SUM(OpeningWeek[Tickets])',banner,3);
  putBox(4,4,'GROSS SALES',head,5);putBox(5,4,'=SUM(OpeningWeek[Gross])',{...type(25,white,blood),numFmt:'"$"#,##0'},5);
  putBox(4,7,'BUSIEST DAY',head,9);
  putBox(5,7,'=IF(C5=0,"No orders",INDEX(OpeningWeek[Day],MATCH(MAX(OpeningWeek[Tickets]),OpeningWeek[Tickets],0)))',banner,9);
  putBox(7,1,'At the door',{...type(17,paper,ink),...left},5);
  putBox(7,7,'Share of all tickets',{...type(17,paper,ink),...left},9);
  ['DATE','DAY','ORDERS','TICKETS','GROSS'].forEach((text,i)=>putBox(8,i+1,text,head));
  for(let i=0;i<7;i++){
    const bg=i%2?linen:paper;
    for(let x=0;x<5;x++){
      const cell='Daily!'+'ABCDE'[x]+(i+2);
      putBox(i+9,x+1,'='+cell,{bg,...x===0?{numFmt:'mmm d'}:x===1?{color:muted}:x===4?{...money,bold:true,color:claret}:{numFmt:digits}});
    }
  }
  s.rules=[{range:[4,8,4,14],rule:{type:'DataBar',min:{Num:0},max:'Max',minLength:0,maxLength:95,
    positive_color:gold,negative_color:blood,show_value:true,is_gradient:false}}];
  putBox(16,1,'WEEK TOTAL',{...type(13,paper,ink),...left},2);
  for(let x=3;x<=5;x++)putBox(16,x,'=SUM('+col(x)+'9:'+col(x)+'15)',{...foot,numFmt:x===5?price:digits});
  putBox(8,7,'PARTIES AT OR ABOVE THE MINIMUM',head,9);
  putBox(9,7,'=IFERROR(C5/SUM(BoxOffice[Seats]),0)',{...type(29,claret,linen),numFmt:'0.0%'},9);
  putBox(10,7,'=D16&" of "&ROWS(BoxOffice[Seats])&" orders"',{bg:linen,color:muted},9);
  // Compare each day's orders, seats and gross. Moving a sale can change
  // the busiest day while leaving all three weekly totals unchanged.
  const checks=seq(7).flatMap(i=>{
    const n=i+9,where='BoxOffice[Seats],">="&B5,BoxOffice[Date],B'+n;
    return ['D'+n+'=COUNTIFS('+where+')','E'+n+'=SUMIFS(BoxOffice[Seats],'+where+')',
      'F'+n+'=SUMIFS(BoxOffice[Gross],'+where+')'];
  });
  const current='AND('+checks.join(',')+')';
  putBox(11,7,'=IF('+current+',"UP TO DATE","REFRESH NEEDED")',type(14,white,blood),9);
  putBox(12,7,'Try a group booking',{...type(15,paper,ink),...left},9);
  ['Set the gold cell B5 to 4.','Use Refresh All in the Data menu.','Check the totals and the Daily tab.','Set B5 to 1 and refresh to reset.'].forEach((v,i)=>
    putBox(13+i,7,v,{...left,size:13,color:ink,bg:i%2?linen:paper},9));
  putBox(18,1,'Minimum seats per order    /    1 to 12',{...type(12,gold,ink),...left},5);
  putBox(18,7,'LOCAL DATA     /     POWER QUERY',{...type(10,paper,ink),align:'right',indent:1},9);
  const cellStyles=[{name:'Normal',builtinId:0,groups:[...cellStyleKeys],format:{}},
    ...[['Marquee',label],['Settlement',sum],['Edit here',entry]].map(([name,format])=>({name,format,groups:['Font','Fill']}))];
  return {name:'Matinee',index:0,sheets:[s,orders,daily],transforms,cellStyles};
}
