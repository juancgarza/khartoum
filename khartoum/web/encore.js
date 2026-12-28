'use strict';
// Two independent settlement sheets. Three inputs change in Inputs!C5:C7.
// The optional revised agreement adds a minimum fee at Settlement!C5.
function encoreWorkbook(earlier=false,minimum=false){
  const ink='#321723',film='#230f1d',wine='#721332',red='#b01c44',paper='#fffaf1',line='#f5e9d9',
    white='#fffdf8',mint='#c3f5da',green='#0e5346',gold='#ffdb91',edit='#ffe5b4';
  const s=sheet('Settlement',[]),t=sheet('Inputs',[]);
  const left={align:'left',indent:1},right={align:'right',indent:1};
  const money={numFmt:'"$"#,##0.00;("$"#,##0.00);"$"0.00'},rate={numFmt:'0.0%'};
  const head=(size,bg=film,color=white)=>({size,bold:true,bg,color});
  function lineOn(tab,row,l,r,value,style){
    if(l<r)tab.merges.push([l,row-1,r,row-1]);
    for(let j=l;j<=r;j++)tab.styles[ref(j,row-1)]={font:'Arial',size:14,align:'center',bg:paper,color:ink,...style};
    put(tab,l,row-1,String(value));
  }
  const use=(...args)=>lineOn(s,...args),entry=(...args)=>lineOn(t,...args);
  for(const tab of [s,t]){
    const isMain=tab===s;
    const widths=isMain?[256,48,256,48,256]:[92,217,146,409];
    const heights=isMain?[45,22,12,27,50,14,28,33,32,32,32,12,30,30,30,14,30]:
      [45,22,12,30,46,46,46,16,32,29,29,14,30];
    Object.assign(tab,{widths:Object.fromEntries(widths.entries()),heights:Object.fromEntries(heights.entries()),
      tabColor:isMain?red:green,hideGrid:true,merges:[],print:{paper:'A4',orientation:'landscape',fit:'page',grid:false,headings:false},
      page:{areas:[[0,0,widths.length-1,heights.length-1]],horizontalCentered:true,verticalCentered:true}});
    for(let y=0;y<heights.length;y++)for(let x=0;x<widths.length;x++)tab.styles[ref(x,y)]={bg:y<2||y===heights.length-1?film:paper};
    const end=widths.length-1;
    lineOn(tab,1,0,1,isMain?'ENCORE':'SHOW INPUTS',{...head(27),...left});
    lineOn(tab,1,2,end,'THE VELVET SPUR    /    BOX OFFICE',{...head(15,film,gold),...right});
    lineOn(tab,2,0,1,earlier?'01    /    EARLIER SHOW':'02    /    LATER SHOW',{...head(11,film,gold),...left});
    lineOn(tab,2,2,end,earlier?'FRIDAY    /    8 PM':'SATURDAY    /    8 PM',{...head(11),...right});
    lineOn(tab,heights.length,0,1,'SCREEN 01    /    EVENING',{...head(11),...left});
    lineOn(tab,heights.length,2,end,'TRAINING COPY    /    USD',{...head(11,film,gold),...right});
  }
  for(const [x,title,value,bg,fg] of [
    [0,'Ticket sales','=Inputs!C5*Inputs!C6',wine,white],
    [2,'Distributor fee',minimum?'=MAX(400,ROUND(A5*E8,2))':'=ROUND(A5*E8,2)',film,gold],
    [4,'Theater share','=ROUND(A5-C5,2)',green,mint]
  ]){
    use(4,x,x,title,head(13,bg,fg));
    use(5,x,x,value,{...head(26,bg,fg),...money});
  }
  for(const [x,sign] of [[1,'−'],[3,"'="]])use(5,x,x,sign,head(23,paper,wine));
  for(const [x,title,value,style,unit,share] of [
    [0,'Paid seats','=Inputs!C5',{},'Sales per paid seat','=ROUND(A5/A8,2)'],
    [2,'Ticket price','=Inputs!C6',money,'Fee per paid seat','=ROUND(C5/A8,2)'],
    [4,'Distributor rate','=Inputs!C7',rate,'Kept per paid seat','=ROUND(E5/A8,2)']
  ]){
    use(7,x,x,title,head(13,film,gold));
    use(8,x,x,value,{...head(17,line,wine),...style});
    use(10,x,x,unit,head(13,line,ink));
    use(11,x,x,share,{...head(17,white,x===4?green:wine),...money});
  }
  use(13,0,4,minimum?'How did a $400 minimum change the theater’s share?':earlier?'Friday is the reference for Saturday’s settlement.':'Why did the theater keep less after selling 20 more seats?',
    {...head(15,line,wine),...left});
  use(14,0,4,minimum?'Select E5, then Review → Explain a change. Use earlier Encore and include the revised formula.':earlier?'Open Saturday’s Encore file. Select Settlement!E5 and choose Review → Explain a change.':
    'Select E5, then Review → Explain a change. Use earlier Encore or choose your own earlier file.',{...left,size:13});
  use(15,0,4,minimum?'Choose Distributor fee. Compare the two rules and what the theater would keep with the earlier rule.':earlier?'Choose this workbook as the baseline. Both files stay local.':
    'Select Ticket price to see its effect. Preview restoring the old price and check the new settlement.',{...left,size:13});
  for(const [x,name] of ['Line','Input','Value','Calculation'].entries())entry(4,x,x,name,head(12,wine));
  for(const [j,[label,value,style,description]] of [
    ['Paid seats',earlier?100:120,{},'Tickets sold after refunds'],
    ['Ticket price',earlier?15:12,money,'Price per paid seat, in US dollars'],
    ['Distributor rate',earlier?'0.2':'0.25',rate,'Share of gross ticket sales']
  ].entries()){
    const row=5+j,bg=j===1?line:white;
    entry(row,0,0,'0'+(j+1)+'  /',{bg,color:wine,bold:true});
    entry(row,1,1,label,{bg,...left,bold:true});
    entry(row,2,2,value,{...head(18,edit,wine),...style});
    entry(row,3,3,description,{bg,...left});
  }
  entry(9,0,1,'Theater share',{...head(15,green,mint),...left});
  entry(9,2,2,'=Settlement!E5',{...head(16,green,mint),...money});
  entry(9,3,3,'After the distributor fee',{...head(13,green,mint),...left});
  entry(10,0,3,'Edit the three amber inputs to try another show. The Settlement tab updates automatically.',{...left,size:13});
  entry(11,0,3,minimum?'The distributor receives the greater of $400 or the percentage fee rounded to cents.':'The fee is rounded to cents on total sales. Per-seat values are rounded separately for display.',{...left,size:13});
  return {name:minimum?'Encore-Minimum':earlier?'Encore-Earlier':'Encore',index:0,sheets:[s,t]};
}

// The optional history exercise uses five in-memory workbooks. Their
// fictional timestamps never enter the library or a user's saved history.
function encoreVersions(id){
  const original=encoreWorkbook(true);
  const versions=[];
  function add(label){
    const at=Date.UTC(2026,9,16,18,10*versions.length);
    const example=new File([serializeBook(original)],label+'.khartoum',{type:'application/json',lastModified:at});
    versions.unshift({example,id,label,at,automatic:false});
  }
  add('Opening terms');
  put(original.sheets[1],2,5,'12');add('Price cut');
  put(original.sheets[1],2,4,'120');add('Added 20 seats');
  put(original.sheets[1],2,6,'0.25');add('Revised split');
  put(original.sheets[0],2,4,'=MAX(400,ROUND(A5*E8,2))');add('Minimum payment');
  return versions;
}
