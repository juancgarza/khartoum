'use strict';

// A formula-only loan schedule. The gallery and the planner share a
// workbook generator so a downloaded file keeps working without the UI.
const projectorTerms=Object.freeze({price:32000,deposit:5000,rate:7.5,months:60,start:'2027-01-31',extra:100,life:5,salvage:20});
function projectorWorkbook(){
  return loanWorkbook(projectorTerms,null,true);
}
function loanWorkbook(terms,source=null,example=false){
  const {price,deposit,rate,months,start,extra,life,salvage}=terms;
  const capacity=360,end=capacity+2;
  const used=new Set((source?.sheets||[]).map(s=>s.name.toLowerCase()));
  const named=new Set((source?.names||[]).map(n=>n.name.toLowerCase()));
  for(const s of source?.sheets||[])for(const t of s.tables||[])named.add(t.name.toLowerCase());
  let prefix='Loan_',suffix=2;
  while([...named].some(n=>n.startsWith(prefix.toLowerCase())))prefix='Loan'+suffix+++'_';
  const names=[],define=(tab,label,x,y)=>{
    const name=prefix+label;
    names.push({name,formula:nameAddress([x,y-1,x,y-1],tab),scope:null});
    return name;
  };
  const ink='#21151e',wine='#5c1631',red='#c21439',deep='#8a1936',gold='#ffcc71',
    cream='#fffaf1',soft='#f7eade',pink='#fbe2df',muted='#744758',white='#ffffff';
  const amount='"$"#,##0.00;("$"#,##0.00);"$0.00"',percent='0.00%',date='mmm d, yyyy';
  const style=(size,color,bg=cream,bold=true)=>({font:'Arial',size,color,bg,bold,align:'center'});
  const left={align:'left',indent:1},right={align:'right',indent:1};
  const light=style(12,cream,wine),strip=style(12,gold,ink),edit=style(17,ink,gold);
  const amountEdit={...edit,numFmt:amount},banner=style(17,white,ink);
  function page(name,widths,rows,tabColor){
    let label=name,n=2;
    while(used.has(label.toLowerCase()))label=name+' '+n++;
    used.add(label.toLowerCase());
    const s=sheet(label,[]);
    Object.assign(s,{widths:Object.fromEntries(widths.entries()),heights:{},merges:[],tabColor,hideGrid:true,
      freezeRows:2,links:{},notes:{},validations:[],
      print:{paper:'A4',fit:'page',orientation:'landscape',headings:false,grid:false},
      page:{horizontalCentered:true,verticalCentered:true,areas:[[0,0,widths.length-1,rows-1]]}});
    return s;
  }
  const plan=page('Plan',[14,128,121,99,96,128,121,126,126,14],20,red);
  const payments=page('Payments',[57,115,123,101,104,107,108,108,100,125],end,deep);
  const base=page('Baseline',[59,111,109,98,107,117,16,83,118,118],end,muted);
  const asset=page('Equipment',[80,138,130,136,125,128,142],37,gold);
  delete plan.freezeRows;asset.freezeRows=7;
  for(const s of [payments,base]){
    s.print.fit='width';s.page.verticalCentered=false;s.page.rows=[0,1];
  }
  function cell(s,y,x,value,fmt,r=x){
    if(x!==r)s.merges.push([x,y-1,r,y-1]);
    for(let j=x;j<=r;j++)s.styles[ref(j,y-1)]={...fmt};
    if(value!=null)put(s,x,y-1,String(value));
  }
  function link(s,x,y,r,title,target,address){
    cell(s,y,x,title,strip,r);
    s.links[ref(x,y-1)]={type:'Internal',location:sheetPrefix(target.name)+address};
  }
  function validate(s,x,y,kind,first,second,message,until=y,allowBlank=false){
    const rule={kind,range:[x,y-1,x,until-1],op:'between',first:String(first),second:String(second),
      allowBlank,message,errorTitle:'Equipment loan',alert:'stop'};
    s.validations.push(rule);return rule;
  }
  const annual=define(plan,'APR',3,5),term=define(plan,'Months',4,5),startDate=define(plan,'Start',5,5);
  const extraCash=define(plan,'Extra',6,5),scheduled=define(plan,'Payment',7,5),principal=define(plan,'Principal',1,8);
  const cost=define(plan,'Cost',1,5),periods=define(plan,'Payoff',8,13);
  const years=define(asset,'Life',1,4),residual=define(asset,'Residual',2,4);
  const ratePerMonth=annual+'/12';
  const pay=sheetPrefix(payments.name),standard=sheetPrefix(base.name),equip=sheetPrefix(asset.name);
  const column=(sheet,id)=>sheet+'$'+id+'$3:$'+id+'$'+end;
  const paid=id=>column(pay,id),original=id=>column(standard,id);
  const date1904=!!source?.date1904;
  function heading(s,title,text,width){
    s.heights[0]=42;s.heights[1]=29;
    cell(s,1,0,title,{...banner,...left},2);
    cell(s,1,3,text,{...style(12,cream,ink,false),...left},width-3);
    link(s,width-2,1,width-1,'Back to plan',plan,'G5');
  }
  heading(payments,'PAYMENTS','Enter a one-time extra payment in gold. Extra used includes your monthly extra.',10);
  heading(base,'BASELINE','IPMT and PPMT split the original loan payments.',10);
  ['No.','Due date','Opening','Interest','Regular','Extra used','One-time','Principal','Paid','Balance'].forEach((label,x)=>
    cell(payments,2,x,label,x===6?style(12,ink,gold):light));
  ['No.','Due date','Payment','Interest','Principal','Balance'].forEach((label,x)=>cell(base,2,x,label,light));
  for(let i=1;i<=capacity;i++){
    const y=i+2,p=y-1,bg=i%2?cream:soft;
    const line=style(13,ink,bg,false),strong={...line,bold:true,color:deep};
    const format=(n,emphasis=false)=>({...(emphasis?strong:line),numFmt:n});
    const planned=(x,f,fmt)=>cell(base,y,x,'=IF(A'+y+'="","",'+f+')',fmt);
    const actual=(x,f,fmt)=>cell(payments,y,x,'=IF(A'+y+'="","",'+f+')',fmt);
    const index='=IF('+i+'<='+term+','+i+',"")';
    const dateF='EDATE('+startDate+',A'+y+')';
    const timing=ratePerMonth+',A'+y+','+term+','+principal;
    cell(base,y,0,index,line);
    planned(1,dateF,format(date));
    planned(2,scheduled,format(amount));
    planned(3,'IF('+annual+'=0,0,-IPMT('+timing+'))',format(amount));
    planned(4,'IF('+annual+'=0,C'+y+',-PPMT('+timing+'))',format(amount));
    planned(5,'IF(A'+y+'='+term+',0,MAX(0,'+(i===1?principal:'F'+p)+'-E'+y+'))',format(amount,true));
    cell(payments,y,0,i===1?'1':'=IF(AND('+i+'<='+term+',N(J'+p+')>0),'+i+',"")',line);
    actual(1,dateF,format(date));
    actual(2,i===1?principal:'J'+p,format(amount));
    actual(3,'C'+y+'*'+ratePerMonth,format(amount));
    actual(4,'IF(A'+y+'='+term+',C'+y+'+D'+y+',MIN('+scheduled+',C'+y+'+D'+y+'))',format(amount));
    actual(5,'MIN(MAX(0,C'+y+'+D'+y+'-E'+y+'),'+extraCash+'+N(G'+y+'))',format(amount));
    cell(payments,y,6,null,{...format(amount,true),bg:i%2?'#ffe2a5':'#ffda8e'});
    // Start with PPMT, then credit the interest saved on prior extras.
    // Subtracting the first month's interest from PMT can erase most of
    // a small principal payment on high-rate, long-duration schedules.
    const opening=i===1?principal:standard+'F'+p;
    actual(7,'IF(A'+y+'='+term+',C'+y+',MIN(C'+y+','+standard+'E'+y+
      '+('+opening+'-C'+y+')*'+ratePerMonth+'+F'+y+'))',format(amount));
    actual(8,'E'+y+'+F'+y,format(amount));
    actual(9,'IF(C'+y+'-H'+y+'<0.000001,0,C'+y+'-H'+y+')',format(amount,true));
  }
  validate(payments,6,3,'number',0,99999999,'Enter zero or a positive one-time payment.',end,true);
  payments.notes.G3='Optional extra for this payment only. Interest accrues first. Amounts are capped at the outstanding balance. Entries after payoff have no effect.';
  // The chart source follows the term in twelve equal intervals. Keep
  // points after an early payoff at zero so the time axes stay aligned.
  ['Month','With extra','Scheduled'].forEach((name,x)=>cell(base,2,x+7,name,light));
  for(let j=0;j<=12;j++){
    const y=j+3;
    cell(base,y,7,'=ROUND('+term+'*'+j+'/12,0)',style(13,ink,soft));
    for(const [x,range] of [[8,paid('J')],[9,original('F')]])
      cell(base,y,x,'=IF(H'+y+'=0,'+principal+',N(INDEX('+range+',H'+y+')))',{...style(13,x===8?red:ink,cream,false),numFmt:amount});
  }
  cell(base,17,7,'LOAN CHECKS',strip,9);
  for(const [row,title,formula] of [
    [18,'Original principal','IF('+annual+'=0,'+principal+',-CUMPRINC('+ratePerMonth+','+term+','+principal+',1,'+term+',0))'],
    [19,'Original interest','IF('+annual+'=0,0,-CUMIPMT('+ratePerMonth+','+term+','+principal+',1,'+term+',0))'],
    [20,'Principal paid','SUM('+paid('H')+')'],
    [21,'Interest paid','SUM('+paid('D')+')']
  ]){
    cell(base,row,7,title,{...style(12,ink,soft),...left},8);
    cell(base,row,9,'='+formula,{...style(13,wine,cream),numFmt:amount});
  }

  // The asset has its own useful life. Book value and principal outstanding
  // are different quantities even when the loan and asset terms coincide.
  cell(asset,1,0,'EQUIPMENT',{...banner,...left},2);
  cell(asset,1,3,'STRAIGHT-LINE DEPRECIATION',strip,4);
  link(asset,5,1,6,'Back to plan',plan,'G5');
  const assetHeights=[42,12,28,43,30,10,30];
  assetHeights.forEach((h,y)=>asset.heights[y]=h);
  ['Cost','Life in years','Residual %','Residual value','Per year','Per month','At payoff'].forEach((v,x)=>cell(asset,3,x,v,light));
  const annualWriteOff=equip+'$E$4';
  const carryingValue=n=>'MAX('+cost+'*'+residual+','+cost+'-'+annualWriteOff+'*('+n+')/12)';
  // Keep the cost column wide enough for the opening price.
  asset.widths[0]=123;
  const assetLine={...style(14,wine,soft),numFmt:amount};
  cell(asset,4,0,'='+cost,assetLine);
  cell(asset,4,1,life,edit);
  cell(asset,4,2,salvage/100,{...edit,numFmt:percent});
  cell(asset,4,3,'=A4*C4',assetLine);
  cell(asset,4,4,'=SLN(A4,D4,B4)',assetLine);
  cell(asset,4,5,'=E4/12',assetLine);
  cell(asset,4,6,'='+carryingValue(periods),{...assetLine,bg:red,color:white});
  validate(asset,1,4,'whole',1,30,'Enter a useful life of 1 to 30 years.');
  validate(asset,2,4,'number',0,1,'Enter a residual value from 0% to 100%.');
  cell(asset,5,0,'Change the two gold assumptions. This illustration uses even monthly depreciation and excludes tax effects.',
    {...style(13,ink,cream,false),...left},6);
  ['Year','Anniversary','Opening','Depreciation','Book value','Loan balance','Book less debt'].forEach((v,x)=>cell(asset,7,x,v,light));
  for(let i=1;i<=30;i++){
    const y=i+7,fmt={...style(13,ink,i%2?cream:soft,false),numFmt:amount};
    const balance='IF(A'+y+'*12>='+term+',0,N(INDEX('+paid('J')+',A'+y+'*12)))';
    cell(asset,y,0,'=IF('+i+'<=$B$4,'+i+',"")',{...fmt,numFmt:'0'});
    const values=['EDATE('+startDate+',12*A'+y+')',i===1?'$A$4':'E'+(y-1),'$E$4',
      'MAX($D$4,C'+y+'-D'+y+')',balance,'E'+y+'-F'+y];
    values.forEach((v,j)=>cell(asset,y,j+1,'=IF(A'+y+'="","",'+v+')',j===0?{...fmt,numFmt:date}:
      j===5?{...fmt,bold:true,color:deep}:fmt));
  }

  const heights=[45,24,12,27,47,12,26,41,13,32,29,32,32,32,32,32,32,12,34,26];
  heights.forEach((h,y)=>{
    plan.heights[y]=h;
    for(let x=0;x<10;x++)plan.styles[ref(x,y)]={bg:y<2||y>=18?ink:cream};
  });
  const box=(...args)=>cell(plan,...args);
  box(1,1,example?'PROJECTOR':'EQUIPMENT LOAN',{...style(27,cream,ink),...left},4);
  box(1,5,example?'THE VELVET SPUR     /     SCREEN 02':'FINANCE     /     FIXED RATE',{...style(15,gold,ink),...right},8);
  box(2,1,'MONTHLY PAYMENTS     /     USD',{...strip,...left},4);
  box(2,5,example?'Try $250 in G5. Watch the payoff date move.':'Change the amounts in gold to compare plans.',
      {...style(13,cream,ink,false),...right},8);
  ['Price','Down payment','Rate / yr','Months','Start date','Extra / mo'].forEach((title,i)=>box(4,i+1,title,light));
  box(4,7,'SCHEDULED PAYMENT',style(12,white,deep),8);
  box(5,1,price,amountEdit);box(5,2,deposit,amountEdit);
  box(5,3,rate/100,{...edit,numFmt:percent});box(5,4,months,edit);
  box(5,5,excelDate(start,date1904),{...edit,size:15,numFmt:date,format:'date'});
  box(5,6,extra,{...amountEdit,bg:'#ffa949'});
  box(5,7,'=-PMT(D5/12,E5,B8)',{...style(23,white,red),numFmt:amount},8);
  validate(plan,1,5,'number',1,99999999,'Enter a price above the down payment, up to $99,999,999.').firstFormula='MAX(1,$C$5+0.01)';
  validate(plan,2,5,'number',0,99999999,'Enter a down payment below the price.').secondFormula='$B$5-0.01';
  validate(plan,3,5,'number',0,1,'Enter an annual rate from 0% to 100%.');
  validate(plan,4,5,'whole',1,capacity,'Enter a whole number of months from 1 to '+capacity+'.');
  validate(plan,5,5,'date',excelDate('1904-01-01',date1904),excelDate('9969-12-31',date1904),'Enter a date from 1904 through 9969.');
  validate(plan,6,5,'number',0,99999999,'Enter zero or a positive monthly extra.');
  if(example){
    plan.scenarios=[0,100,250,500].map(value=>({
      name:value?'$'+value+' extra each month':'Scheduled payments only',
      inputs:[{address:'G5',value:String(value)}]
    }));
    plan.scenarioIndex=1;
    plan.scenarioResults=['D8','F8','H8'];
  }
  plan.notes.G5='Extra principal each month. Add one-time extras in column G of the payments sheet. No prepayment fees are assumed.';
  plan.notes.D5='Nominal annual interest rate. For example, type 7.5% or 0.075.';
  plan.notes.H5='PMT uses the annual rate divided by twelve. Only the display rounds amounts to cents.';
  plan.notes.F5='The first monthly payment falls one month after this date. Each due date is measured from the original start date.';
  const figure=(mask,accent=false)=>({...style(22,accent?white:wine,accent?red:pink),numFmt:mask});
  const interest='SUM('+original('D')+')-SUM('+paid('D')+')';
  const figures=[
    ['AMOUNT FINANCED','=B5-C5',figure(amount)],
    ['PAID IN FULL','=EDATE(F5,I13)',figure('mmm d, yyyy')],
    ['INTEREST SAVED','=IF(OR(SUM('+paid('F')+')=0,ABS('+interest+')<0.000001),0,'+interest+')',figure(amount,true)],
    ['MONTHS SAVED','=E5-I13',figure('0')]
  ];
  figures.forEach(([title,value,fmt],j)=>{
    const x=1+j*2;
    box(7,x,title,j===2?style(12,cream,deep):light,x+1);
    box(8,x,value,fmt,x+1);
  });
  box(10,1,'Outstanding balance by month',{...banner,...left},4);
  box(10,5,'Payment comparison',{...banner,...left},8);
  box(11,5,'LOAN TOTALS',{...light,...left},6);
  box(11,7,'Scheduled',light);box(11,8,'With extra',style(12,white,deep));
  const rows=[
    ['First payment','H5','INDEX('+paid('I')+',1)',amount],
    ['Number of payments','E5','COUNT('+paid('A')+')','0'],
    ['Final payment','H5','INDEX('+paid('I')+',I13)',amount],
    ['Interest paid','SUM('+original('D')+')','SUM('+paid('D')+')',amount],
    ['Total paid on loan','SUM('+original('C')+')','SUM('+paid('I')+')',amount],
    ['Book value at payoff',carryingValue('H13'),carryingValue('I13'),amount]
  ];
  rows.forEach(([label,a,b,numFmt],i)=>{
    const fmt=style(13,ink,i%2?cream:soft,false);
    box(i+12,5,label,{...fmt,...left,bold:i===4},6);
    box(i+12,7,'='+a,{...fmt,numFmt});
    box(i+12,8,'='+b,{...fmt,bold:true,color:deep,numFmt});
  });
  plan.plots=[{...defaultPlot,kind:'line',sheet:base.name,l:7,t:1,r:9,d:14,x:1,y:10,
    width:436,height:213,dx:2,dy:3,legend:true}];
  link(plan,1,19,2,'01    Payments',payments,'G3');
  link(plan,3,19,4,'02    Baseline',base,'A3');
  link(plan,5,19,6,'03    Equipment',asset,'B4');
  const tests=[standard+'J18-B8',standard+'J19-H15',standard+'J20-B8','I16-B8-I15','H16-B8-H15'];
  const proof=tests.map(text=>'ABS('+text+')<0.01').join(',');
  box(19,7,'=IF(AND('+proof+'),"TOTALS MATCH","CHECK SCHEDULE")',style(13,white,deep),8);
  box(20,1,'USD    /    End-of-period payments. Full precision. Fees, taxes and insurance excluded.',
    {...style(12,cream,ink,false),...left},8);
  return {name:example?'Projector':'Equipment loan',index:0,sheets:[plan,payments,base,asset],names,...(date1904?{date1904:true}:{})};
}
