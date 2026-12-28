"use strict";
// One seven-week sales ledger feeds both the worksheet formulas and a
// two-table model. The release plan is a small bounded integer program.
function steeplechaseWorkbook(){
  const zones=['Lawn','Rail','Club'];
  const counts=[[14,21,15,28,31,29,42],[8,11,12,10,16,18,25],[3,5,3,7,4,6,12]];
  const colors={ink:'#252025',wine:'#511427',red:'#b81839',cream:'#fff9f4',gold:'#ffdda2',
    blue:'#134975',paper:'#ffffff',muted:'#6f565d',tint:'#f5ebed'};
  const {ink,wine,red,cream,gold,blue,paper,muted,tint}=colors;
  const heading={bg:wine,color:paper,bold:true,align:'left'};
  const money={numFmt:'"$"#,##0;[Red]("$"#,##0);"-"'};
  const editable={bold:true,bg:gold,color:blue,align:'center',size:15};
  const print={orientation:'landscape',fit:'page',grid:false};
  function table(name,fields,rows,widths){
    const tab=sheet(name,[fields,...rows.map(row=>row.map(String))]);
    tab.tables=[{name,range:[0,0,fields.length-1,rows.length],header:true,totals:false,stripes:true,
      style:'TableStyleMedium3',columns:fields.map(name=>({name}))}];
    tab.widths=Object.fromEntries(widths.entries());
    tab.freezeRows=1;tab.print={...print};tab.heights={0:38};
    for(let j=0;j<fields.length;j++)tab.styles[ref(j,0)]={...heading};
    return tab;
  }
  const ledger=table('Reservations',['Week','Zone','Tickets'],seq(7).flatMap(week=>
    zones.map((zone,i)=>[week+1,zone,counts[i][week]])),[140,160,130]);
  ledger.validations=[{kind:'list',options:zones,range:[1,1,1,21]},
    {kind:'whole',op:'between',first:'0',second:'9999',range:[2,1,2,21]}];
  const rates=table('Rates',['Zone','Price','Cost','Demand','Minutes','Vouchers'],[
    ['Lawn',38,10,430,1,0],['Rail',80,25,228,3,1],['Club',148,56,143,5,3]
  ],[150,125,125,130,120,130]);
  for(let y=1;y<4;y++)for(const x of [1,2])rates.styles[ref(x,y)]={...money};
  const plan=sheet('Box office',[]);
  const heights=[46,24,40,9,30,26,30,36,30,30,29,29,9,30,26,29,29,29,33,9,28];
  Object.assign(plan,{hideGrid:true,merges:[],heights:Object.fromEntries(heights.entries()),print,
    widths:Object.fromEntries([171,111,111,111,156,109,111,107].entries())});
  const cell=(x,row,text,style={})=>{
    plan.styles[ref(x,row-1)]={bg:row%2?cream:paper,color:ink,align:x===0||x===4&&row<=12?'left':'center',...style};
    if(text!=null)put(plan,x,row-1,String(text));
  };
  const band=(l,row,r,text,style)=>{
    if(l!==r)plan.merges.push([l,row-1,r,row-1]);
    for(let x=l;x<=r;x++)cell(x,row,x===l?text:null,style);
  };
  const label={bg:tint,color:muted,bold:true,size:12};
  band(0,1,3,'Steeplechase',{...heading,bg:red,size:23,indent:1});
  band(4,1,7,'RACE   07      /      BOX OFFICE      /      SATURDAY',{...heading,bg:ink,align:'center',color:gold,size:13});
  const sale='=IFERROR(CUBEVALUE("ThisWorkbookDataModel","[Measures].[Ticket sales]"),'+
    'SUMPRODUCT(B7:D7,XLOOKUP(B6:D6,Rates[Zone],Rates[Price])))';
  const status='=IF(OR(MIN(H7:H9)<0,B8>B10,C8>C10,D8>D10),"Over limit",IF(H7=0,"Sold out","On sale"))';
  const metrics=[['PLANNED CROWD','=SUM(B7:D8)'],['ADDED MARGIN','=SUMPRODUCT(B8:D8,B9:D9)',money],
    ['BOOKED SALES',sale,money],['CAPACITY CHECK',status]];
  for(const [i,[name,formula,format]] of metrics.entries()){
    const bg=[wine,ink,wine,ink][i];
    band(i*2,2,i*2+1,name,{bg,color:'#efc9bd',align:'center',bold:true,size:11});
    band(i*2,3,i*2+1,formula,{bg,color:i===1?gold:paper,align:'center',bold:true,size:21,...format});
  }
  for(const row of [4,13,20])band(0,row,7,'',{bg:cream});
  band(0,5,3,'01    /    Which tickets should we release?',heading);
  band(4,5,7,'02    /    What fits?',{...heading,bg:red});
  ['Stand',...zones,'Resource','Used','Limit','Left'].forEach((v,x)=>cell(x,6,v,label));
  const resources=['Seats','Staff minutes','Drink vouchers'];
  for(const [i,name] of ['Already booked','Release now','Margin per ticket','Unsold demand','Minutes per ticket','Vouchers / ticket'].entries())
    cell(0,i+7,name,i===1?{...heading,color:gold}:{bold:i<3});
  for(let i=0;i<3;i++){
    const x=i+1,c=col(x);
    const lookup=key=>'XLOOKUP('+c+'$6,Rates[Zone],Rates['+key+'])';
    cell(x,7,'=IFERROR(CUBEVALUE("ThisWorkbookDataModel","[Rates].[Zone].&["&'+c+'$6&"]","[Measures].[Seats]"),'+
      'SUMIF(Reservations[Zone],'+c+'$6,Reservations[Tickets]))',{bold:true});
    cell(x,8,[100,60,22][i],editable);
    cell(x,9,'='+lookup('Price')+'-'+lookup('Cost'),{...money,bold:true});
    cell(x,10,'=MAX(0,'+lookup('Demand')+'-'+c+'7)');
    cell(x,11,'='+lookup('Minutes'));
    cell(x,12,'='+lookup('Vouchers'));
    cell(4,7+i,resources[i],{bold:true});
    cell(5,7+i,i===0?'=A3':'=SUMPRODUCT(B7:D7,B'+(10+i)+':D'+(10+i)+')+SUMPRODUCT(B8:D8,B'+(10+i)+':D'+(10+i)+')');
    cell(6,7+i,[610,1331,435][i],editable);
    cell(7,7+i,'=G'+(7+i)+'-F'+(7+i),{bold:true});
  }
  band(4,10,7,'Find the best release',{...label,align:'left'});
  band(4,11,7,'Open Data → Solver, then choose Solve.',{align:'left',bold:true});
  band(4,12,7,'Review the margin before applying the proposal.',{align:'left',color:muted,size:12});
  band(0,14,3,'03    /    Advance sales',heading);
  band(4,14,7,'TICKETS BOOKED PER WEEK',{...heading,bg:ink,color:gold,align:'right',size:11,indent:1});
  cell(0,15,'Stand',label);
  for(let i=0;i<3;i++)cell(0,16+i,zones[i],{bold:true});
  cell(0,19,'Booked',{...heading,bg:ink});
  for(let x=1;x<=7;x++){
    const c=col(x);
    cell(x,15,x,{...label,numFmt:'"Week "0'});
    for(let r=16;r<=18;r++)cell(x,r,'=SUMIFS(Reservations[Tickets],Reservations[Zone],$A'+r+',Reservations[Week],'+c+'$15)');
    cell(x,19,'=SUM('+c+'16:'+c+'18)',{...heading,align:'center',bg:ink});
  }
  band(0,21,7,'Gold cells are inputs. Edit a booking in Reservations or adjust prices and demand in Rates.',{...label,align:'left'});
  plan.validations=[[1,7,3,7],[6,6,6,8]].map(range=>({range,kind:'whole',op:'between',first:'0',second:'100000',allowBlank:false}));
  plan.rules=[
    {range:[7,6,7,8],rule:{type:'CellIs',operator:'LessThan',formula:'0',format:{fill:{color:red},font:{color:paper,b:true}}}},
    {range:[1,7,3,7],rule:{type:'Formula',formula:'B8>B10',format:{fill:{color:red},font:{color:paper,b:true}}}},
    {range:[1,15,7,17],rule:{type:'DataBar',positive_color:'#d97888',is_gradient:false,min:{Num:0},max:'Max'}}
  ];
  const dataModel={table:'Reservations',links:[{table:'Rates',field:'Zone',key:'Zone'}],measures:[
    {name:'Seats',op:'SUM',column:'Tickets'},
    {name:'Ticket sales',op:'FORMULA',column:'',formula:'SUMX(Reservations,Reservations[Tickets]*RELATED(Rates[Price]))'},
    {name:'Direct costs',op:'FORMULA',column:'',formula:'SUMX(Reservations,Reservations[Tickets]*RELATED(Rates[Cost]))'},
    {name:'Margin',op:'FORMULA',column:'',formula:'[Ticket sales]-[Direct costs]'}
  ]};
  const next={name:'Steeplechase',index:0,sheets:[plan,ledger,rates],dataModel,
    queries:[{name:'Booked by stand',source:'sheets',sql:'SELECT r.Zone, SUM(r.Tickets) AS Sold, SUM(r.Tickets * (p.Price - p.Cost)) AS Margin\nFROM Reservations r JOIN Rates p ON r.Zone=p.Zone\nGROUP BY r.Zone ORDER BY Margin DESC'}],
    macros:[{name:'Optimize release',source:'SHEET "Box office"\nSOLVE SAVED'},
      {name:'Reset release',source:'SHEET "Box office"\nSET B8 100\nSET C8 60\nSET D8 22\nSET G7 610\nSET G8 1331\nSET G9 435'}]};
  const previous=book,live=model;
  try{
    book=next;model=freshModel();
    setSolverNames(prepareSolver({objective:'C3',direction:1,changing:'B8:D8',method:'2',nonnegative:true,relax:false,
      constraints:[{left:'F7:F9',relation:1,right:'G7:G9'},{left:'B8:D8',relation:1,right:'B10:D10'},{left:'B8:D8',relation:4,right:''}]}));
  }finally{book=previous;model=live}
  return next;
}
function openSteeplechase(){loadBook(steeplechaseWorkbook());select(1,7)}
