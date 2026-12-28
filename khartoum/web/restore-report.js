'use strict';
// Recalculate the numerical search independently with ordinary worksheet
// formulas. A ranking can be checked in Excel. The validation decisions
// are snapshots and still require the original workbook for replay.
function restoreReport(data,result,scope){
  const s=result.search,all=data.combinations-1,end=6+all;
  const {matches}=restoreSearch(scope,data,s.goalCell?{...s,goalCell:undefined}:s);
  const common={prefix:'Restore',scope:'Result cell    /    '+data.address+(s.goalCell?'     ·     Fixed goal '+s.goalCell:'')+
    '      ·      Earlier '+data.earlier+'      ·      Current '+data.current+
    (data.resultType?'     /     Excel '+data.dateSystem+' · Tolerance and distance in days':''),
    note:'Numbers and addresses included. Original expressions, text inputs and file names omitted.'};
  const labels={equal:'Exactly',at_least:'At least',at_most:'At most'};
  const outcome={met:'Already met',blocked:'Blocked',unreachable:'No match',proposed:'Proposed'}[s.status];
  const choice=s.status==='met'?all+1:s.choice;
  const tab=(name,title,head,widths,rows,caption)=>{
    const page=snapshotReportSheet(common,name,title,head,widths,rows,caption);
    delete page.tables;
    for(let x=0;x<head.length;x++)for(let y=4;y<rows.length+5;y++){
      page.styles[ref(x,y)]=y===4?{bold:true,bg:'#66132e',color:'#fff7e8'}:
        {bg:y%2?'#fffaf2':'#f7f1e5',color:'#351526'};
    }
    return page;
  };
  const first=tab('Target','01    /    Reach a target',
    ['Target','Rule','Tolerance','Max edits','Considered','Matches','Trial','Result','Rank check','At export'],
    [130,118,115,112,122,100,90,130,127,132],
    [[s.goal,labels[s.relation],s.tolerance,s.maxEdits,'','',choice??'','','',outcome]],
    'The proposed result keeps the current definitions. See Candidates for the independent ranking. Trial and review status stay fixed at export.');
  put(first,4,5,'=SUM(Candidates!C6:C'+end+')');
  put(first,5,5,'=SUM(Candidates!F6:F'+end+')');
  if(choice)put(first,7,5,'=Candidates!D'+(end+1-choice));
  put(first,8,5,'=IF(COUNTIF(Candidates!I6:I'+end+',TRUE)='+data.combinations+',"Matches","Check")');
  const header=['Input','Address','','Current','Earlier','Allow','Choice','Selected','',''];
  for(let x=0;x<header.length;x++){
    put(first,x,8,header[x]);
    first.styles[ref(x,8)]={bold:true,color:'#fff7e8',bg:'#66132e'};
  }
  first.merges.push([1,8,2,8],[7,8,9,8]);
  data.items.forEach((item,j)=>{
    const y=j+9,formula=changeDefinition(item);
    const chosen=choice&&((choice-1)&(1<<j))===0;
    const row=[j+1,item.address,'',formula?changeLiteralLabel(item,true):String(item.current),formula?changeLiteralLabel(item,false):String(item.earlier),
      s.allow.includes(item.address)?'Yes':'No',choice?(chosen?'Earlier':'Current'):'',choice?
        (formula?(data.replacement==='removed'?'Keep current input':'Keep current formula'):String(chosen?item.earlier:item.current)):''];
    first.merges.push([1,y,2,y],[7,y,9,y]);
    for(const [x,v] of row.entries()){
      put(first,x,y,x===1?excelLiteral(v):String(v));
      first.styles[ref(x,y)]={bg:chosen?'#c3f5da':'#fffaf2',color:'#351526',bold:!!chosen};
    }
  });
  const foot=data.inputs+10;
  first.merges.push([0,foot,9,foot]);
  put(first,0,foot,'The rank check compares calculated ranks with Blood. Worksheet validation and new errors were checked on the original copies.');
  first.styles[ref(0,foot)]={bg:'#26191f',color:'#ffdc96',bold:true};
  first.heights[foot]=28;
  const entries=[];
  for(let mask=all;mask>=0;mask--){
    const rank=matches.indexOf(mask)+1;
    const label=mask+1===choice?outcome:!rank?'':rank<=s.skipped?'Blocked':'Untested';
    const edits=data.items.filter((_,j)=>!(mask&(1<<j))).length;
    entries.push([mask+1,edits,'','','','','',rank,'',label]);
  }
  const candidates=tab('Candidates','02    /    Candidate ranking',
    ['Trial','Edits','Allowed','Result','Distance','Meets goal','Excel rank','Blood rank','Agrees','At export'],
    [86,85,94,138,140,118,116,112,96,128],entries,
    'Rank zero excludes a trial. Fewer edits win, then smaller distance from the target, then higher trial number. Only reviewed trials were checked on the worksheet.');
  const col=x=>'$'+x+'$6:$'+x+'$'+end;
  for(let y=5;y<5+entries.length;y++){
    const row=y+1,mask=all-(y-5);
    const tests=['B'+row+'<=Target!$D$6'];
    data.items.forEach((item,j)=>{
      if(!(mask&(1<<j)))tests.push(changeDefinition(item)?'FALSE':'Target!$F$'+(j+10)+'="Yes"');
    });
    put(candidates,2,y,'=IF(AND('+tests.join(',')+'),1,0)');
    put(candidates,3,y,'=Trials!'+ref(data.inputs+2,mask+5));
    put(candidates,4,y,'=ABS(D'+row+'-Target!$A$6)');
    put(candidates,5,y,'=IF(AND(C'+row+'=1,IF(Target!$B$6="At least",D'+row+'>=Target!$A$6,'+
      'IF(Target!$B$6="At most",D'+row+'<=Target!$A$6,E'+row+'<=Target!$C$6))),1,0)');
    const fewer='('+col('B')+'<B'+row+')',same='('+col('B')+'=B'+row+')';
    const closer='('+col('E')+'<E'+row+')',tie='('+col('E')+'=E'+row+')*('+col('A')+'>A'+row+')';
    put(candidates,6,y,'=IF(F'+row+'=0,0,1+SUMPRODUCT(('+col('F')+'=1)*('+fewer+'+'+same+'*('+closer+'+'+tie+'))))');
    put(candidates,8,y,'=G'+row+'=H'+row);
    if(choice===mask+1)for(let x=0;x<10;x++)candidates.styles[ref(x,y)]={bold:true,bg:'#c3f5da',color:'#0e5346'};
  }
  if(data.resultType){
    changeResultStyle(first,0,5,data);
    if(choice)changeResultStyle(first,7,5,data);
    changeIntervalStyle(first,2,5);
    for(let row=5;row<5+entries.length;row++){
      changeResultStyle(candidates,3,row,data);
      changeIntervalStyle(candidates,4,row);
    }
  }
  const report=changeReport(data);
  for(const [j,tab] of report.sheets.entries())put(tab,0,0,tab.rows[0][0].replace(/^\d+/,String(j+3).padStart(2,'0')));
  report.name='Target evidence';report.sheets.unshift(first,candidates);
  return report;
}
