"use strict";
// A deterministic, local workbook. The same source builds the example in
// the File menu, the .khartoum download and the interoperable XLSX example.
function tackRoomWorkbook(){
  const branches=['Austin','Denver','Phoenix'],all='All branches';
  const catalog=[
    ['Saddle pad','Tack',68,37],['Leather reins','Tack',96,51],['Lead rope','Tack',32,14],
    ['Riding gloves','Apparel',44,21],['Boot socks','Apparel',18,8],
    ['Dandy brush','Care',24,10],['Hoof pick','Care',12,5]
  ];
  const dark='#24191f',wine='#521426',red='#b61435',ink='#362932',muted='#705d65',
    ivory='#fffaf7',soft='#f6edf0',gold='#f4c7a2',white='#ffffff';
  const cash={format:'currency',decimals:0},percent={format:'percent',decimals:1};
  const title={bg:dark,bold:true,color:white,align:'left'},label={bold:true,color:muted,bg:soft,size:12};
  const body={color:ink},stripe=y=>y%2?'#fffaf7':white;
  const sheetOf=(name,rows,widths)=>{
    const tab=sheet(name,rows.map(row=>row.map(String)));
    tab.widths=Object.fromEntries(widths.map((width,i)=>[i,width]));
    tab.heights={};tab.merges=[];tab.hideGrid=true;
    tab.print={orientation:'landscape',fit:'page',grid:false};
    return tab;
  };
  const paint=(tab,l,t,r,d,style)=>{
    for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
      const id=ref(x,y);
      tab.styles[id]={...tab.styles[id],...style};
    }
  };
  const band=(tab,l,y,r,value,style)=>{
    if(l!==r)tab.merges.push([l,y,r,y]);
    put(tab,l,y,value);
    paint(tab,l,y,r,y,style);
  };
  const fields=['Day','Branch','Item','Qty','Price','Sales','Profit','Category','Month'];
  const calc=[
    '=IFERROR(XLOOKUP([@Item],Products[Item],Products[Price]),0)',
    '=[@Qty]*[@Price]',
    '=[@Sales]-[@Qty]*IFERROR(XLOOKUP([@Item],Products[Item],Products[Cost]),0)',
    '=XLOOKUP([@Item],Products[Item],Products[Category],"")',
    '=IF([@Day]="","",DATE(YEAR([@Day]),MONTH([@Day]),1))'
  ];
  const records=[fields];
  for(let month=1;month<=6;month++)for(let visit=0;visit<5;visit++)for(let b=0;b<branches.length;b++){
    const sku=(month*3+visit*2+b*5)%catalog.length;
    const day=1+visit*5+b;
    const units=1+(month*5+visit*7+b*3+visit*month)%8+(month>3?1:0);
    const serial=Date.UTC(2026,month-1,day)/86400000+25569;
    records.push([serial,branches[b],catalog[sku][0],units,...calc]);
  }
  const last=records.length;
  records.push(['Visible','','','=SUBTOTAL(109,[Qty])','','=SUBTOTAL(109,[Sales])','=SUBTOTAL(109,[Profit])']);
  const ledger=sheetOf('Ledger',records,[127,138,174,83,103,108,107,120,115]);
  ledger.tables=[{name:'Orders',range:[0,0,8,last],header:true,totals:true,stripes:true,style:'TableStyleMedium3',
    columns:fields.map((name,i)=>({name,...(i===0?{label:'Visible'}:{}),
      ...([3,5,6].includes(i)?{total:'sum'}:{}),...(i>=4?{formula:calc[i-4]}:{})}))}];
  ledger.freezeRows=1;
  ledger.validations=[
    {kind:'list',range:[1,1,1,last-1],options:branches},
    {kind:'range',range:[2,1,2,last-1],source:'Products[Item]'},
    {kind:'whole',range:[3,1,3,last-1],op:'between',first:'1',second:'10000'}
  ];
  paint(ledger,0,1,0,last-1,{format:'date',numFmt:'mmm d, yyyy'});
  paint(ledger,8,1,8,last-1,{format:'date',numFmt:'mmm yyyy'});
  paint(ledger,4,1,6,last,cash);paint(ledger,3,1,3,last-1,{bold:true,color:red});
  ledger.notes={D2:'Change the quantity to update sales, profit and the report.',F1:'Sales use the current price in Catalog.'};
  const products=['Item','Category','Price','Cost','Units sold','Gross profit'];
  const stock=['=SUMIF(Orders[Item],[@Item],Orders[Qty])','=SUMIF(Orders[Item],[@Item],Orders[Profit])'];
  const prices=sheetOf('Catalog',[products,...catalog.map(row=>[...row,...stock])],[180,148,112,112,125,162]);
  prices.tables=[{name:'Products',range:[0,0,5,catalog.length],header:true,totals:false,stripes:true,style:'TableStyleMedium3',
    columns:products.map((name,j)=>({name,...(j>=4?{formula:stock[j-4]}:{})}))}];
  paint(prices,2,1,3,7,{...cash,color:red,bold:true});paint(prices,5,1,5,7,cash);
  band(prices,0,9,5,'Pricing scenario',title);
  band(prices,0,10,5,'Change a red price or cost to reprice every order for that item. Undo restores your last edit.',{...body,bg:ivory});
  prices.heights[9]=34;prices.heights[10]=35;
  const dash=sheetOf('Report',[[]],[157,151,112,84,91,28,113,121,117,105]);
  dash.freezeRows=2;
  const include='(Orders[Qty]>0)*IF($B$2="All branches",Orders[Branch]<>"",Orders[Branch]=$B$2)';
  const list='=GROUPBY(Orders[Item],HSTACK(Orders[Sales],Orders[Profit],Orders[Qty]),SUM,0,0,-2,'+include+')';
  const months='=LET(t,GROUPBY(Orders[Month],HSTACK(Orders[Sales],Orders[Profit]),SUM,0,0,1,'+include+
    '),sales,CHOOSECOLS(t,2),gross,CHOOSECOLS(t,3),HSTACK(TEXT(CHOOSECOLS(t,1),"mmm"),sales,gross,IFERROR(gross/sales,0)))';
  const cross='=PIVOTBY(Orders[Branch],Orders[Category],Orders[Sales],SUM,0,1,1,1,1)';
  for(let y=0;y<24;y++)dash.heights[y]=25;
  Object.assign(dash.heights,{0:44,1:33,2:14,3:24,4:36,5:14,6:30,15:14,16:30});
  band(dash,0,0,1,'Tack Room',{...title,size:23,bg:red});
  band(dash,2,0,6,'Retail sales    /    January – June 2026',{...title,size:14});
  band(dash,7,0,9,'KHARTOUM     /     USD',{...title,color:gold,size:12,align:'right'});
  band(dash,0,1,0,'Branch',{...body,bg:soft,bold:true});
  band(dash,1,1,1,all,{color:red,bold:true,bg:'#ffe3df'});
  dash.validations=[{kind:'list',range:[1,1,1,1],options:[all,...branches],allowBlank:false}];
  band(dash,2,1,9,'Choose a branch in B2. Change units in Ledger or prices in Catalog to recalculate sales.',{color:muted,bg:soft,size:13});
  for(const [l,r,caption,formula,fmt] of [
    [0,1,'SALES','=SUM(CHOOSECOLS(A9#,2))',cash],
    [2,3,'GROSS PROFIT','=SUM(CHOOSECOLS(A9#,3))',cash],
    [4,4,'MARGIN','=IFERROR(C5/A5,0)',percent],
    [6,7,'UNITS SOLD','=SUM(CHOOSECOLS(A9#,4))',{format:'number',decimals:0}],
    [8,9,'SALES PER ORDER','=IFERROR(A5/SUM('+include+'),0)',{format:'currency',decimals:2}]
  ]){
    const bg=l===0?wine:ivory;
    band(dash,l,3,r,caption,{...label,bg,color:l===0?gold:muted,align:'left',size:11});
    band(dash,l,4,r,formula,{...fmt,bold:true,bg,color:l===0?white:ink,align:'left',size:l===4?18:21});
  }
  band(dash,0,6,4,'Products by sales',title);
  band(dash,6,6,9,'Sales and gross profit by month',title);
  band(dash,0,16,4,'Sales by category    /    All branches',title);
  band(dash,6,16,9,'Monthly results',title);
  ['Product','Sales','Profit','Units','Share'].forEach((name,x)=>put(dash,x,7,name));
  ['Month','Sales','Profit','Margin'].forEach((name,j)=>put(dash,j+6,17,name));
  for(const [l,r,y] of [[0,4,7],[0,4,17],[6,9,17]]){
    paint(dash,l,y,r,y,{...label,align:'right'});paint(dash,l,y,l,y,{align:'left'});
  }
  put(dash,0,8,list);put(dash,4,8,'=IFERROR(CHOOSECOLS(A9#,2)/A5,0)');
  put(dash,0,17,cross);put(dash,6,18,months);
  for(const [l,r,t,d] of [[0,4,8,14],[0,4,18,21],[6,9,18,23]]){
    for(let y=t;y<=d;y++){
      paint(dash,l,y,r,y,{color:ink,bg:stripe(y),...cash});
      paint(dash,l,y,l,y,{format:'general',align:'left',bold:true});
    }
  }
  paint(dash,3,8,3,14,{format:'number',decimals:0});
  paint(dash,4,8,4,14,percent);paint(dash,9,18,9,23,percent);
  paint(dash,0,21,4,21,{bg:soft,color:wine,bold:true});
  dash.rules=[{range:[1,8,1,14],rule:{type:'DataBar',positive_color:'#fb7c83',negative_color:red,show_value:true,is_gradient:false}}];
  dash.plots=[{...defaultPlot,kind:'column',palette:'Blood',l:6,t:17,r:8,d:23,x:6,y:7,width:446,height:200,legend:true}];
  dash.notes={A9:'One GROUPBY formula ranks seven products for the selected branch.',
    A18:'PIVOTBY always compares all branches.',G19:'One LET formula groups dates and calculates monthly margins.'};
  band(dash,0,23,4,'Edit A9 or A18 to customize the live summaries.',{color:muted,size:12,bg:ivory});
  return {name:'Tack Room',index:0,sheets:[dash,ledger,prices],
    macros:[{name:'Reset branch selection',source:'SHEET "Report"\nSET B2 All branches\nASSERT =A5=SUM(Orders[Sales])'}],
    queries:[{name:'Branch margins',source:'sheets',sql:'SELECT Branch, SUM(Sales) AS sales, SUM(Profit) AS profit,\n  ROUND(100.0 * SUM(Profit) / SUM(Sales),1) AS margin_pct\nFROM Orders GROUP BY Branch ORDER BY sales DESC'}]};
}
function openTackRoom(){
  loadBook(tackRoomWorkbook());
  select(1,1);
}
