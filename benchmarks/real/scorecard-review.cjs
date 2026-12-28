// Counts from the untimed runs. Enter the underlying counts and let the
// worksheet compute the denominators, percentages and reconciliations.
'use strict';
const {ink,wine,red,gold,cream,linen,dark,light,hot,plum,left,int,headline,label,
  col,sheet,cell,band,bar}=require('../../khartoum/web/report-kit.cjs');
const rate={numFmt:'0.000%'};
function page(name,title,section,widths,caption){
  const t=sheet(name,widths,[47,38,9,36,...Array(16).fill(34)],red,4);
  cell(t,1,0,title,headline,1);
  cell(t,1,2,section,label,widths.length-1);
  if(caption)cell(t,2,0,caption,{...plum,...left},widths.length-1);
  return t;
}
function note(t,n,message){
  cell(t,n,0,message,{...left,size:14,bg:n%2?cream:linen,color:wine},Object.keys(t.widths).length-1);
}
function series(t,n,values,ratios=[],total=false){
  const theme=total?dark:{...light,bg:n%2?cream:linen};
  values.forEach((v,i)=>cell(t,n,i,v,{...theme,...(i?ratios.includes(i)?rate:int:left),size:14}));
}
const sum=(i,last)=>'=SUM('+col(i)+'5:'+col(i)+last+')';
const divide=(a,b)=>'=IFERROR('+a+'/'+b+',0)';
function excel(d){
  const t=page('Excel','Excel cases','GRID    /    MICROSOFT EXCEL 16.0   ·   BUILD 20527',
    [206,114,118,114,119,121,107,115],
    'Each row names the source of the tests. All answers were compared with the same Excel for Windows build.');
  band(t,4,['Test source','Files','Cases','Skipped','Scored','Matched','Other','Match rate']);
  function result(n,name,files,cases,skip,pass,total){
    series(t,n,[name,files,cases,skip,'=C'+n+'-D'+n,pass,'=E'+n+'-F'+n,divide('F'+n,'E'+n)],[7],total);
  }
  d.formulas.items.forEach((r,i)=>result(i+5,r.label,r.files,r.cases,r.skip,r.pass));
  result(13,'All cases',sum(1,12),sum(2,12),sum(3,12),sum(5,12),true);
  cell(t,15,0,'Equal weight per source',{...plum,...left},1);
  cell(t,15,2,'=AVERAGE(H5:H12)',{...hot,...rate});
  cell(t,15,3,'H13 gives each scored case equal weight.',{...plum,...left},7);
  note(t,17,'Other includes a different value, error or spill, an unsupported function, or an evaluation failure.');
  note(t,18,'Skipped cases do not enter either rate. This score covers these formulas and test inputs only.');
  t.rules=[bar([6,4,6,11])];
  return t;
}
function lookup(d){
  const {items,rest}=d.formulas.index,all=[...items,...rest],last=items.length+7;
  const t=page('Lookup','Find a function','GRID    /    CASES BY FIRST LISTED FUNCTION',
    [145,124,95,92,96,103,92,111,111]);
  t.freezeRows=7;
  // Keep both the editable name and its result in view on a phone.
  t.heights[2]=36;
  t.print.fit='width';t.print.repeat=true;t.print.titles=true;
  t.page={rows:[0,6],horizontalCentered:true};
  cell(t,2,0,'Enter name in B2',{...plum,...left,shrink:true});
  cell(t,2,1,'XLOOKUP',{bg:gold,color:ink,bold:true,numFmt:'@',shrink:true});
  cell(t,2,2,'Try SUM, BESSELI or RAND. A dash means no scored cases.',{...plum,...left},8);
  cell(t,3,0,'=IF(A5="No entry","Unknown name. Try SUM.",IF(C5=0,"No GRID cases",IF(E5=0,"All cases skipped",F5&" of "&E5&" scored cases matched")))',
    {...dark,color:gold,shrink:true},1);
  cell(t,3,2,'Only scored cases count toward the match rate.',label,8);
  const fields=['Name','Registry','Cases','Skipped','Scored','Matched','Other','Match rate','Multiple'];
  band(t,4,fields);
  const names='$A$8:$A$'+last,query='UPPER(TRIM($B$2))';
  // MATCH understands wildcards. Also check the returned name for equality.
  const found='INDEX('+names+',MATCH('+query+','+names+',0))';
  cell(t,5,0,'=IFERROR(IF(EXACT('+query+','+found+'),'+query+',"No entry"),"No entry")',{...hot,...left,shrink:true});
  for(let i=1;i<fields.length;i++){
    const x=col(i),formula='=IFERROR(INDEX('+x+'8:'+x+last+',MATCH($A5,'+names+',0)),"—")';
    cell(t,5,i,formula,{...hot,...(i===1?{}:i===7?rate:int)});
  }
  const hint={...left,bg:linen,color:wine,shrink:true};
  cell(t,6,0,'Case counts and match rates →',hint,1);
  cell(t,6,2,'Multiple counts cases listing several functions. Any call can affect the result.',hint,8);
  band(t,7,fields,plum);
  for(const [i,r] of all.entries()){
    const n=i+8;
    // Keep TRUE and FALSE searchable as names, including after XLSX export.
    const name=/^(TRUE|FALSE)$/.test(r.name)?"'"+r.name:r.name;
    series(t,n,[name,r.status||'Group',r.cases,r.skip,'=C'+n+'-D'+n,r.pass,'=E'+n+'-F'+n,
      '=IF(E'+n+'=0,"—",F'+n+'/E'+n+')',r.multiple],[7],i>=items.length);
  }
  for(let n=8;n<=last+2;n++)t.styles['A'+n].shrink=true;
  t.rules=[bar([6,7,6,last-1])];
  return t;
}
function archive(d){
  const t=page('Archive','Real workbooks','SPREADSHEETBENCH    /    SAVED FORMULA RESULTS',
    [165,102,128,119,122,106,116,104,113],
    'Files are grouped by external workbook parts and direct volatile calls. A saved result can be stale.');
  band(t,4,['Workbook group','Files','Compared','Exact','Matched','Other','Match rate','Scorable','All match']);
  function result(n,name,files,checked,exact,matched,withAnswers,allMatched,total){
    series(t,n,[name,files,checked,exact,matched,'=C'+n+'-E'+n,divide('E'+n,'C'+n),withAnswers,allMatched],[6],total);
  }
  d.archive.items.forEach((r,i)=>result(i+5,r.label,r.files,r.checked,r.exact,r.matched,r.withAnswers,r.allMatched));
  result(9,'All files',...[1,2,3,4,7,8].map(i=>sum(i,8)),true);
  band(t,11,['File check','Opened','Calculated','Reopened','Stable','Warnings','All match','No cache','Volatile']);
  const {open,copies,excluded}=d.archive;
  series(t,12,['All files',open.load,open.calculated,open.reopened,copies.stable,open.withWarnings,divide('I9','H9'),excluded.missing,excluded.volatile],[6]);
  const {files,withInputs,withPreview,matches:c,gained,equal,fewer,lost,mixedGains,fullyMatched}=d.archive.sources;
  band(t,14,['Saved inputs','Linked files','Previews','Compared','Before','After','Gained','Lost','Match rate']);
  series(t,15,['Copies only',files,withPreview,c.checked,c.before,'=E15+G15-H15',c.improved,c.regressed,
    '=IF(D15=0,"—",F15/D15)'],[8]);
  band(t,17,['Preview files','Compared','More','Same','Fewer','Any loss','Mixed gain','All match','All match %']);
  series(t,18,['Copies only','=SUM(C18:E18)',gained,equal,fewer,lost,mixedGains,fullyMatched,divide('H18','B18')],[8]);
  note(t,19,'More, Same and Fewer compare match counts per file. A mixed gain means more matches overall but at least one lost match.');
  note(t,20,withInputs+' files contained saved inputs. Before and After count matches in the same '+c.files+' previews with comparable answers.');
  note(t,21,'The preview uses values stored inside each file. They can be stale. The original results above stay unchanged.');
  note(t,22,'Scorable files have at least one comparable result. G12 is the share where every comparable result matched.');
  note(t,23,'Matched includes exact results and numbers within tolerance. No cache and Volatile count excluded formula cells.');
  note(t,24,'Stable means that a save and reopen kept formulas, array shapes, sheet order and calculated results within tolerance.');
  note(t,25,'Opening a file does not guarantee every Excel feature survived. Check the import warnings before saving a copy.');
  t.rules=[bar([5,4,5,7])];
  return t;
}
function pairs(d){
  const t=page('Pairs','Compare files','AGENT    /    REPLAY CHANGES IN BOTH WORKBOOKS',
    [191,119,118,108,119,124,122,121],
    'For each pair, look for an explanation of one comparable numeric result. The same files can appear in several pairs.');
  band(t,4,['Pair type','Pairs','Verified','Other','Verified %','Changed','Both match','Revised']);
  function result(n,name,pairs,verified,changed,bothChanged,revised,total){
    series(t,n,[name,pairs,verified,'=B'+n+'-C'+n,divide('C'+n,'B'+n),changed,bothChanged,revised],[4],total);
  }
  d.pairs.items.forEach((r,i)=>result(i+5,r.label,r.pairs,r.verified,r.changed,r.bothChanged,r.revised));
  result(8,'All pairs',...[1,2,5,6,7].map(i=>sum(i,7)),true);
  const v=d.pairs.target;
  band(t,10,['Target trials','Attempted','Proposed','Other','Proposed %','Single edit','Checks','Checks / plan']);
  series(t,11,['Restore a result',v.attempted,v.proposed,'=B11-C11',divide('C11','B11'),v.single,v.checks,divide('G11','C11')],[4]);
  t.styles.H11.numFmt='0.00';
  note(t,13,'Verified means the explanation survived recalculation in both files. Changed counts verified pairs with a different result.');
  note(t,14,'Both match counts changed pairs where both results agreed with the saved values. Revised includes a formula change.');
  note(t,15,'Target trials use an eligible subset. A proposal needs review before it can change any inputs.');
  t.rules=[bar([4,4,4,6],{Num:1})];
  return t;
}
function investigator(d){
  const v=d.investigation;
  const t=page('Investigate','Investigation','AGENT    /    UP TO EIGHT READS PER WORKBOOK',
    [248,120,114,117,117,109,132,120],
    'The first lead points to evidence worth checking. Complete means the requested checks finished within the grant.');
  band(t,4,['First lead','Files','Run share','Review status','','Files','Other checks','Count']);
  v.leads.forEach((r,i)=>series(t,i+5,[r.label,r.books,divide('B'+(i+5),'$B$13')],[2]));
  series(t,13,['Runs with results','=SUM(B5:B12)','=SUM(C5:C12)'],[2],true);
  const data=[['Complete',v.complete,'Steps',v.steps],['Limited',v.limited,'Unavailable',v.unavailable],
    ['Blocked',v.blocked,'Date files',v.dates.files],['Failed',v.failures,'Dates tried',v.calendar.tried],
    ['Total','=SUM(F5:F8)','Suggested',v.calendar.suggested],['Source files',v.files,'Direct check',v.dates.suggested],
    ['Unaccounted','=F10-F9','Found %',divide('H9','H10')]];
  data.forEach(([status,n,other,m],i)=>{
    const theme=i===4?dark:{bg:i%2?linen:cream};
    cell(t,i+5,3,status,{...theme,...left},4);
    cell(t,i+5,5,n,{...theme,...int});
    cell(t,i+5,6,other,{...theme,...left});
    cell(t,i+5,7,m,{...theme,...(i===6?rate:int)});
  });
  note(t,15,'Run share excludes blocked runs and failed files. No lead can include partial checks. A workbook can still contain errors.');
  note(t,16,'In a separate date trial, the agent used formula clues to decide when to try 20 calendar and date order combinations.');
  note(t,17,'Found % counts how many suggestions the agent found compared with testing every eligible file. Check the original dates.');
  t.rules=[bar([2,4,2,11],{Num:1})];
  return t;
}
function recovery(d){
  const t=page('Recovery','Input recovery','AGENT    /    ONE CHANGED INPUT PER COPY',
    [187,195,104,111,108,112,117,127]);
  const options=d.fixes.map(r=>r.label);
  cell(t,2,0,'Original results',{...plum,...left});
  cell(t,2,1,options[0],{bg:gold,color:ink,bold:true,size:15});
  t.validations=[{kind:'list',range:[1,1,1,1],options}];
  cell(t,2,2,'Choose a group in B2 to inspect the proposals.',{...plum,...left},7);
  band(t,4,['Original group','Copies','First lead','Restored','Wrong','No plan','Restored %','Checks']);
  d.fixes.forEach((r,i)=>{
    const n=i+5;
    series(t,n,[r.label,r.books,r.first,r.exact,r.wrong,'=B'+n+'-D'+n+'-E'+n,divide('D'+n,'B'+n),r.checks],[6]);
  });
  const lookup=i=>'=INDEX('+col(i)+'5:'+col(i)+'7,MATCH(B2,A5:A7,0))';
  series(t,9,['=B2',...Array.from({length:7},(_,i)=>lookup(i+1))],[6],true);
  band(t,11,['Original group','Silent changes','Restored','Share','Controls','Proposed','First lead %','Offered']);
  d.fixes.forEach((r,i)=>{
    const n=i+12;
    series(t,n,[r.label,r.silent,r.silentExact,divide('C'+n,'B'+n),r.control,r.controlProposal,
      divide('C'+(n-7),'B'+(n-7)),r.offered],[3,6]);
  });
  note(t,16,'First lead counts the right cell ranked first. Restored requires the original value and address. No plan includes refusals.');
  note(t,17,'Silent changes differed from saved results without an error. Controls omitted the original value from the candidate list.');
  note(t,18,'Matching originals had no observed errors or saved differences. The other copies started with issues or incomplete checks.');
  t.rules=[bar([6,4,6,6],{Num:1}),bar([3,11,3,13],{Num:1})];
  return t;
}
function reviewSheets(data){return [excel(data),lookup(data),archive(data),pairs(data),investigator(data),recovery(data)]}
module.exports={reviewSheets};
