// A count-only workbook built from the current release's public receipts.
// It contains no cell values, formulas or paths from the source workbooks.
'use strict';
const assert=require('node:assert/strict');

const groups={
  screened:'Screened',arrayOrDataTable:'Array or table',arrayConstant:'Array constant',
  definedName:'Defined names',specialLiteral:'Special literal',structuredOrLinked:'Structured',
  external:'External',volatileOrLinked:'Volatile or linked',missingCache:'Missing answers',noFormulas:'No formulas'
};
const options=['All files',...Object.values(groups)];
const platforms={
  'cellrune/online':'Excel Online',
  'cellrune/desktop-2021':'Excel for Mac 2021',
  'apache-poi/formula-eval-test-data':'Excel 2013  /  Apache POI',
  'apache-poi/matrix-formula-eval-test-data':'Excel 2016  /  POI matrices'
};

const {ink,wine,red,rose,gold,cream,linen,paper,muted,dark,light,hot,plum,left,int,percent,headline,label,col,sheet,cell,band,bar}=require('../../khartoum/web/report-kit.cjs');
function rows(report,baseline){
  return report.cases.map((r,i)=>{
    const b=baseline.cases[i];
    assert.equal(b.id,r.id);
    const group=groups[b.excluded??'screened'];
    assert(group);
    return {task:'SB-'+r.id,group,sheets:r.open.tabs,warnings:r.open.warnings,formulas:b.formulas,
      live:r.calculation?.live??0,saved:b.cached,matched:r.calculation?.matched??0,
      stable:r.save.stable??0,control:r.save.recomputed??0};
  });
}
function files(data){
  const t=sheet('Files',[124,165,132,105,117,118,99,99,114,122,112,105,112],[39],wine,1);
  t.freezeCols=1;
  t.hideGrid=false;
  t.print.fit='width';t.print.repeat=true;t.print.titles=true;t.page={rows:[0,0],horizontalCentered:true};
  const fields=['Task','Group','Result','Sheets','Warnings','Formulas','Live','Saved','Matched','Different','Missing','Stable','Control'];
  // Name the table even for current-row references. Excel accepts either
  // syntax. LibreOffice needs an explicit table name inside the table too.
  const calculated={
    Result:'=IF(Runs[@Formulas]=0,"No formulas",IF(Runs[@Missing]>0,"Incomplete",IF(Runs[@Different]>0,"Review","Match")))',
    Different:'=Runs[@Saved]-Runs[@Matched]',Missing:'=Runs[@Formulas]-Runs[@Saved]'
  };
  band(t,1,fields,{...plum,size:13});
  for(const r of data)t.rows.push([r.task,r.group,calculated.Result,r.sheets,r.warnings,r.formulas,
    r.live,r.saved,r.matched,calculated.Different,calculated.Missing,r.stable,r.control].map(String));
  t.tables=[{name:'Runs',range:[0,0,fields.length-1,data.length],header:true,totals:false,stripes:true,
    style:'TableStyleMedium3',columns:fields.map(name=>calculated[name]?{name,formula:calculated[name]}:{name})}];
  t.rules=[4,9,10].map(x=>({range:[x,1,x,data.length],rule:{type:'CellIs',operator:'GreaterThan',formula:'0',
    format:{fill:{color:rose},font:{color:wine,b:true}}}}));
  return t;
}
function overview(){
  const t=sheet('Overview',[157,176,13,167,70,82,87,92,104],
    [47,39,9,33,...Array(10).fill(32),38,9,33,32,32],red);
  cell(t,1,0,'Workbook check',headline,1);
  cell(t,1,3,'KHARTOUM     /     SPREADSHEETBENCH VERIFIED',label,8);
  cell(t,2,0,'File group',{...plum,...left});
  cell(t,2,1,options[0],{bg:gold,color:ink,bold:true,size:15});
  t.validations=[{kind:'list',range:[1,1,1,1],options}];
  cell(t,2,3,'Choose a group in B2 to explore its results. Try External.',{...plum,...left},8);
  const summary=[
    ['Files opened','Task'],['Sheets','Sheets'],['Files with alerts','Warnings'],
    ['Live formulas','Live'],['Saved answers','Saved'],['Matches','Matched'],['Differences','Different'],
    ['Missing answers','Missing'],['Agreement',null],['Stable results','Stable'],['Cache test','Control']
  ];
  const sum=(field,group)=>{
    const range='Runs['+field+']',key='Runs[Group]';
    const total=field==='Task'?'COUNTA('+range+')':field==='Warnings'?'COUNTIF('+range+',">0")':'SUM('+range+')';
    if(!group)return total;
    const where=key+','+group;
    return field==='Task'?'COUNTIF('+where+')':field==='Warnings'?'COUNTIFS('+where+','+range+',">0")':
      'SUMIF('+where+','+range+')';
  };
  for(const [i,[title,field]] of summary.entries()){
    const n=i+4,bg=i%2?linen:cream;
    const f=field?'=IF($B$2="All files",'+sum(field)+','+sum(field,'$B$2')+')':'=IF(B8=0,"n/a",B9/B8)';
    const theme=!field?hot:n===10?{bg:rose,color:wine,bold:true}:{bg,color:ink};
    cell(t,n,0,title,{...theme,...left,size:14});
    cell(t,n,1,f,{...theme,bold:true,size:field?16:19,...field?int:percent});
  }
  band(t,4,['File group','Files','Live','Saved','Matches','Rate'],dark,3);
  for(let n=5;n<=15;n++){
    const total=n===15,theme=total?plum:{bg:n%2?cream:linen};
    cell(t,n,3,total?'All files':options[n-4],{...theme,...left});
    for(const [k,field] of ['Task','Live','Saved','Matched'].entries()){
      const f=total?'SUM('+col(4+k)+'5:'+col(4+k)+'14)':sum(field,'$D'+n);
      cell(t,n,4+k,'='+f,{...theme,...int});
    }
    cell(t,n,8,'=IF(G'+n+'=0,"n/a",H'+n+'/G'+n+')',{...theme,...percent,bold:true});
  }
  t.rules=[bar([8,4,8,13],{Num:1})];
  cell(t,15,0,'=IF(B8=0,"No saved answers","Matched / saved answers")',{...dark,color:gold},1);
  cell(t,17,0,'FIND A WORKBOOK',label,1);
  cell(t,17,3,'HOW TO READ THIS SHEET',label,8);
  for(const [i,[a,b]] of [
    ['Files → filter Result to Review.','Agreement uses only formulas with an answer saved in the file.'],
    ['Recheck → inspect eight examples.','Cache test counts results unchanged after replacing saved answers.']
  ].entries()){
    const style={...left,size:14,bg:i?linen:cream};
    cell(t,18+i,0,a,style,1);
    cell(t,18+i,3,b,style,8);
  }
  return t;
}

function recheck(report){
  const t=sheet('Recheck',[127,164,99,97,98,99,99,115],
    [47,36,10,34,...report.rechecks.map(()=>33),9,36,34,10,37,34,34],red);
  cell(t,1,0,'Review changes',headline,1);
  cell(t,1,2,'EIGHT WORKBOOKS    /    SAVED ANSWERS',label,7);
  cell(t,2,0,'Open Export → Excel compatibility → Recheck. The first two counts come from the Files table.',{...plum,...left},7);
  band(t,4,['Task','Action','Saved','Before','After','Gained','Still off','Reset'],dark);
  for(const [i,r] of report.rechecks.entries()){
    const n=i+5,bg=i%2?linen:cream;
    const lookup=field=>'=INDEX(Runs['+field+'],MATCH($A'+n+',Runs[Task],0))';
    const values=['SB-'+r.id,r.action,lookup('Saved'),lookup('Matched'),r.after.matched,
      '=E'+n+'-D'+n,'=C'+n+'-E'+n,r.edits?r.restored.matched:'No edit'];
    values.forEach((v,x)=>cell(t,n,x,v,{...x<2?left:int,bg,...(x===1?{bold:true,color:wine}:{}),size:14}));
  }
  t.rules=[bar([5,4,5,11])];
  cell(t,14,0,'UNDO CHECK',{...dark,...left,color:gold},1);
  cell(t,14,2,'=IF(SUMPRODUCT(--(H5:H11=D5:D11))=7,"Seven edits reversed","Review the reset counts")',{...plum,...left},7);
  cell(t,15,0,'The date, link and table choices are separate experiments. The Overview always uses the original defaults.',{...left,bg:linen},7);
  cell(t,17,0,'TRAILING SPACES',{...dark,...left,color:gold},1);
  cell(t,17,2,'=G12',{...hot,...int,size:18});
  cell(t,17,3,'differences in the last file remain in the results.',{...left,...plum},7);
  cell(t,18,0,'A dot in Recheck marks a trailing space. The original text stays intact, even when the cells look the same.',{...left},7);
  cell(t,19,0,'Saved answers can be stale. Confirm dates and data sources with the author before accepting a change.',{...left,bg:linen},7);
  return t;
}

function functions(results){
  const t=sheet('Functions',[242,87,94,111,86,92,113,95],
    [48,36,10,35,44,44,44,44,12,36,32,32,32,12,36,32,32,32],wine);
  cell(t,1,0,'Formula checks',headline);
  cell(t,1,1,'CELLRUNE    /    SAVED EXCEL RESULTS',label,7);
  cell(t,2,0,'Each case checks the full output, including the shape of an array. A single case can return several cells.',{...plum,...left},7);
  band(t,4,['Source','Cases','Passed','Case rate','Cells','Agreed','Cell rate','Stable'],dark);
  for(const [i,r] of results.entries()){
    const n=i+5;
    assert(platforms[r.name]);
    const values=[platforms[r.name],r.cases,r.matched,'=C'+n+'/B'+n,r.cells,r.matchedCells,'=F'+n+'/E'+n,r.stable];
    values.forEach((v,x)=>cell(t,n,x,v,{bg:i%2?linen:cream,...x===0?{...left,bold:true,color:wine}:
      x===3||x===6?{...percent,bold:true}:int}));
  }
  t.rules=[bar([3,4,3,7],{Num:1}),bar([6,4,6,7],{Num:1})];
  for(const [k,lines] of [
    ['What counts as stable?',
      'A stable case kept its live formula and produced the same output after export to XLSX and reimport in Khartoum.',
      'A case can be stable even if its first answer differs from Excel. The rates above use the stored Excel answers.',
      'The two CellRune rows cover the same formulas in different Excel environments. Read them separately.'],
    ['Why can a result differ?',
      'Precision affects Bessel functions, complex numbers formatted as text and some financial answers.',
      'Function availability, regional settings and forecast behavior vary by Excel version and platform.',
      'The observations come from saved workbooks. This run used the local Blood engine without a live Excel session.']
  ].entries()){
    for(const [i,line] of lines.entries())cell(t,10+5*k+i,0,line,i?{...left,bg:i%2?cream:linen}:label,7);
  }
  return t;
}
function structure(counts){
  const t=sheet('Structure',[219,97,110,107,115,109,129],[43,35,8,33],wine,4);
  t.print.fit='width';t.page={rows:[0,3],horizontalCentered:true};
  cell(t,1,0,'File structure',headline);
  cell(t,1,1,'XLSX    /    SELECTED ATTRIBUTES AFTER EXPORT',label,6);
  cell(t,2,0,'Extra and missing items count only the properties checked. A match here cannot establish identical layout.',{...left,...plum},6);
  band(t,4,['Feature','Files','Original','In both','Exported','Missing','Extra'],dark);
  const names=Object.keys(counts).sort();
  for(const [i,key] of names.entries()){
    const n=i+5,r=counts[key];
    const title=key.replace(/([A-Z])/g,' $1').toLowerCase();
    const vals=[title[0].toUpperCase()+title.slice(1),r.files,r.source,r.matched,r.output,
      '=C'+n+'-D'+n,'=E'+n+'-D'+n];
    vals.forEach((v,x)=>cell(t,n,x,v,{bg:i%2?linen:cream,...x?int:left}));
  }
  t.rules=[{range:[5,4,6,3+names.length],rule:{type:'CellIs',operator:'GreaterThan',formula:'0',
    format:{fill:{color:rose},font:{color:wine,b:true}}}}];
  return t;
}
function method(report){
  const t=sheet('Readme',[162,738],[47,...Array(17).fill(33)],ink);
  cell(t,1,0,'Method',headline);
  cell(t,1,1,'KHARTOUM     /     WORKBOOK COMPATIBILITY',label);
  const lines=[
    ['Source','Overview and Files cover 400 SpreadsheetBench Verified tasks. See Excel and Archive for the larger runs.'],
    ['Unit','Each file belongs to the first applicable group. A file may contain features from other groups.'],
    ['Screened','The fixed subset used for cross-engine checks. It is already included in All files.'],
    ['Structured','A structured reference or a bracketed link. Array or table includes what-if data tables.'],
    ['Live','Formula cells still calculated after removing cached answers. Missing counts formulas without a saved answer.'],
    ['Agreement','Text, booleans and errors must agree exactly. Numbers use a tolerance of 1e-9 × max(1, |a|, |b|).'],
    ['Stable','Results that stayed the same through a Khartoum XLSX export and reopen.'],
    ['Control','Results unchanged when replacing cached answers before opening. Iteration may need a previous value.'],
    ['Review','In Files, filter Result to Review for disagreements or Incomplete for files without all saved answers.'],
    ['Defaults','English, month first. Links remain disconnected until you choose a source. No changes from Recheck are applied.'],
    ['Sources','See benchmarks/results/parity.json, structure.json and functions.json in the source checkout.'],
    ['Guide','See khartoum/docs/compatibility.md for limits, reproduction instructions and source links.'],
    ['Workbook data',report.dataset],['Application',report.appSha256],['Blood Wasm',report.wasmSha256]
  ];
  for(const [i,[title,body]] of lines.entries()){
    cell(t,i+2,0,title,{...i%2?dark:plum,...left});
    cell(t,i+2,1,body,{bg:i%2?linen:cream,...left,size:i>=12?12:13,...i>=12?{font:'OpenMono',color:muted}:{}});
  }
  return t;
}
function build(report,baseline,cases,features,extra){
  const data=rows(report,baseline);
  assert.equal(data.length,400);
  assert.deepEqual(report.rechecks.map(r=>r.edits),[1,1,1,1,1,1,1,0]);
  assert.equal(report.rechecks.at(-1).action,'Trailing spaces');
  return {name:'Khartoum Compatibility',index:0,
    sheets:[overview(),files(data),recheck(report),functions(cases.results),structure(features.counts),
      ...require('./scorecard-review.cjs').reviewSheets(extra),method(report)]};
}
module.exports={build,groups,options};
