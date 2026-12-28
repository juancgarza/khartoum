'use strict';
// A fictional settlement. A missing peso quote affects four starting
// formulas and nine downstream results. The quote is independently
// printed on the cashier's slip. Nothing reads it into the editable input.
function intermissionWorkbook(){
  const main=sheet('Statement',[]),shows=sheet('Shows',[]);
  const night='#151726',paper='#fff9ec',ivory='#fffaee',red='#ad203f',wine='#72132c',sand='#f6e9ce',
    gold='#ffce79',green='#104c41',mint='#c3f4db',ink='#291829';
  const left={align:'left',indent:1},right={align:'right',indent:1};
  const money={numFmt:'"$"#,##0.00;("$"#,##0.00);"$"0.00'},pesos={numFmt:'"MX$"#,##0'};
  const tag=(size,bg=night,color=ivory)=>({size,bold:true,bg,color});
  function text(s,row,l,r,content,style){
    if(l!==r)s.merges.push([l,row-1,r,row-1]);
    for(let x=l;x<=r;x++)s.styles[ref(x,row-1)]={font:'Arial',size:14,align:'center',bg:paper,color:ink,...style};
    put(s,l,row-1,String(content));
  }
  for(const s of [main,shows]){
    const summary=s===main;
    const widths=summary?[250,44,250,44,250]:[204,154,154,160,166];
    const heights=summary?[48,23,14,30,50,15,28,36,15,27,32,15,33,31,31,13,25]:
      [48,23,15,42,31,34,34,34,14,31,36,15,35,32,32,15,25];
    Object.assign(s,{widths:Object.fromEntries(widths.entries()),heights:Object.fromEntries(heights.entries()),
      tabColor:summary?red:green,hideGrid:true,merges:[],print:{paper:'A4',orientation:'landscape',fit:'page',grid:false,headings:false},
      page:{areas:[[0,0,4,16]],horizontalCentered:true,verticalCentered:true}});
    for(let y=0;y<heights.length;y++)for(let x=0;x<widths.length;x++)s.styles[ref(x,y)]={bg:paper};
    text(s,1,0,1,summary?'INTERMISSION':'SHOW LEDGER',{...tag(25),...left});
    text(s,1,2,4,'THE VELVET SPUR    /    MONTERREY',{...tag(14,night,gold),...right});
    text(s,2,0,1,summary?'01    /    NIGHTLY STATEMENT':'02    /    CURRENCY CONVERSION',{...tag(11,night,gold),...left});
    text(s,2,2,4,'SATURDAY    /    SCREEN 01',{...tag(11),...right});
    text(s,17,0,1,'BOX OFFICE    /    TRAINING COPY',{...tag(11),...left});
    text(s,17,2,4,'CASHIER SLIP    0418    /    MXN PER USD',{...tag(11,night,gold),...right});
  }
  for(const [x,title,formula,bg,fg,metric,amount,film,pesosFormula] of [
    [0,'Net tickets','=SUM(Shows!E6:E8)',wine,ivory,'Gross tickets','=SUM(Shows!D6:D8)','Matinee','=Shows!B6'],
    [2,'Concessions','=Shows!D11',night,gold,'Distributor fees','=A8-A5','Evening','=Shows!B7'],
    [4,'Net receipts','=A5+C5',green,mint,'Net tickets per show','=ROUND(A5/3,2)','Late show','=Shows!B8']
  ]){
    text(main,4,x,x,title,{...tag(14,bg,fg)});
    text(main,5,x,x,formula,{...tag(25,bg,fg),...money});
    text(main,7,x,x,metric,{...tag(13,night,gold)});
    text(main,8,x,x,amount,{...tag(17,sand,wine),...money});
    text(main,10,x,x,film+'  /  MXN',{...tag(13,sand,ink)});
    text(main,11,x,x,pesosFormula,{...tag(15,ivory,ink),...pesos});
  }
  for(const [x,sign] of [[1,"'+"],[3,"'="]])text(main,5,x,x,sign,tag(23,paper,wine));
  text(main,13,0,4,'Cashier slip 0418    /    Confirmed rate    18.00 MXN per USD',{...tag(15,sand,wine),...left});
  text(main,14,0,4,'One missing rate left 13 errors on two sheets. Trace the paths to E5 before checking the rate.',{...left,size:13});
  text(main,15,0,4,'Review → Trace issues. Test 18 in Shows!D4, then run the checks. Net receipts should be $4,380.',{...left,size:13});
  text(shows,4,0,2,'Rate applied    /    MXN per USD',{...tag(14,green,mint),...left});
  text(shows,4,3,3,'0',{...tag(20,gold,wine),numFmt:'0.00'});
  text(shows,4,4,4,'Editable input',tag(13,sand,wine));
  for(const [col,title] of ['Show','Sales · MXN','Fee','Gross · USD','Net · USD'].entries())
    text(shows,5,col,col,title,tag(13,night,gold));
  for(const [j,[title,amount,fee]] of [['Matinee',36000,'10%'],['Evening',27000,'12%'],['Late show',18000,'14%']].entries()){
    const row=j+6,bg=j===1?sand:ivory;
    text(shows,row,0,0,title,{bg,...left});
    text(shows,row,1,1,amount,{bg,...pesos});
    text(shows,row,2,2,fee,{bg,numFmt:'0%'});
    text(shows,row,3,3,'=ROUND(B'+row+'/$D$4,2)',{bg,...money});
    text(shows,row,4,4,'=ROUND(D'+row+'*(1-C'+row+'),2)',{bg,bold:true,...money});
  }
  for(const [col,title] of ['Counter','Sales · MXN','Cost · MXN','Net · USD','Shift'].entries())
    text(shows,10,col,col,title,tag(13,night,gold));
  text(shows,11,0,0,'Concessions',{...left});
  text(shows,11,1,1,9000,pesos);text(shows,11,2,2,1800,pesos);
  text(shows,11,3,3,'=ROUND((B11-C11)/$D$4,2)',{bold:true,...money});
  text(shows,11,4,4,'All shows',{});
  text(shows,13,0,4,'Cashier slip 0418    /    Confirmed rate    18.00 MXN per USD',{...tag(15,sand,wine),...left});
  text(shows,14,0,4,'Divide peso amounts by the confirmed rate. Ticket fees vary by show.',{...left,size:13});
  text(shows,15,0,4,'Concession costs come out in pesos before conversion. All six results on Statement are in USD.',{...left,size:13});
  return {name:'Intermission',index:0,sheets:[main,shows]};
}
