'use strict';
const assert=require('node:assert/strict');
const {ink,wine,red,rose,gold,cream,linen,dark,hot,plum,left,int,percent,headline,label,
       sheet,cell,band,bar}=require('./report-kit.cjs');

const choices=['All files','Matched','Review','No formulas','Failed'];
const fields=[
  ['File','id',115],['State','state',130],['First finding','reason',184],
  ['Tabs','sheets'],['Formulas','formulas'],['Checked','checked'],['Matched','matched'],
  ['Different','changes'],['Missing','missing'],['Pending','held'],['Skipped','skipped'],
  ['Warnings','warnings'],['XLSX changes','exportChanges',151],['Export notes','exportNotes',145],
  ['Export held','exportHeld',137],['Iteration','iteration'],['Concealed','concealed',125],
  ['Trailing spaces','trailing',152]
];
const inventory=[
  ['File','id',115],['Date system','dateSystem',146],['Hidden tabs','hidden',145],['Names','names'],
  ['Tables','tables'],['Pivots','pivots'],['Charts','charts'],['Rules','rules'],['Validation','validations',128],
  ['Shapes','shapes'],['Pictures','pictures'],['Controls','controls'],['Links','links']
];
function fileList(rows,title,name,columns){
  const t=sheet(title,columns.map(c=>c[2]||119),[40],wine,1);
  t.freezeCols=1;t.hideGrid=false;t.print.fit='width';t.print.repeat=true;t.print.titles=true;
  t.page={rows:[0,0],horizontalCentered:true};
  band(t,1,columns.map(c=>c[0]),{...plum,size:13});
  t.tables=[{name,range:[0,0,columns.length-1,rows.length],header:true,totals:false,
    stripes:true,style:'TableStyleMedium3',columns:columns.map(([name])=>({name}))}];
  for(const row of rows)t.rows.push(columns.map(([,key])=>String(row[key]??'')));
  if(columns===fields)t.rules=[7,8,9,10,11,12,13,14].map(x=>({range:[x,1,x,rows.length],
    rule:{type:'CellIs',operator:'GreaterThan',formula:'0',format:{fill:{color:rose},font:{color:wine,b:true}}}}));
  return t;
}
const stats=[
  ['Files','id'],['Sheets','sheets'],['Formulas','formulas'],['Checked','checked'],
  ['Matches','matched'],['Differences','changes'],['No saved answer','missing'],['Pending','held'],
  ['Skipped','skipped'],['Agreement','rate'],['XLSX changes','exportChanges']
];
const tableRef=key=>'FileChecks['+fields.find(v=>v[1]===key)[0]+']';
function aggregate(key,by){
  if(!by)return (key==='id'?'COUNTA(':'SUM(')+tableRef(key)+')';
  const cond=tableRef('state')+','+by;
  return key==='id'?'COUNTIF('+cond+')':'SUMIF('+cond+','+tableRef(key)+')';
}
function overview(){
  const t=sheet('Summary',[160,172,13,172,89,105,111,120],
    [46,41,9,35,36,36,36,36,36,35,34,34,36,36,12,33,34,34],red);
  cell(t,1,0,'Excel file checks',headline,1);
  cell(t,1,3,'KHARTOUM     /     LOCAL WORKBOOK REVIEW',label,7);
  cell(t,2,0,'File status',{...plum,...left});
  cell(t,2,1,choices[0],{bg:gold,color:ink,bold:true,size:16});
  t.validations=[{kind:'list',range:[1,1,1,1],options:choices}];
  cell(t,2,3,'Choose a status in B2. Use the Files tab for individual results.',{...plum,...left},7);
  for(const [i,[title,key]] of stats.entries()){
    const n=i+4,rate=key==='rate';
    const f=rate?'=IF(B7=0,"n/a",B8/B7)':'=IF($B$2="All files",'+aggregate(key)+','+aggregate(key,'$B$2')+')';
    const theme=rate?hot:key==='changes'?{bg:rose,color:wine,bold:true}:{bg:i%2?linen:cream};
    cell(t,n,0,title,{...theme,...left});
    cell(t,n,1,f,{...theme,bold:true,size:rate?20:16,...rate?percent:int});
  }
  band(t,4,['Status','Files','Checked','Matched','Different'],dark,3);
  const keys=['id','checked','matched','changes'];
  for(const [i,state] of choices.slice(1).entries()){
    const n=i+5,bg=i%2?linen:cream;
    cell(t,n,3,state,{...left,bg,bold:true,color:wine});
    for(const [k,key] of keys.entries())cell(t,n,k+4,'='+aggregate(key,'$D'+n),{...int,bg});
  }
  cell(t,9,3,'All files',{...plum,...left});
  for(const [k,x] of [...'EFGH'].entries())cell(t,9,4+k,'=SUM('+x+'5:'+x+'8)',{...plum,...int});
  t.rules=[bar([4,4,4,7])];
  cell(t,10,3,'READING THE RESULTS',label,7);
  for(const [i,text] of [
    'Matched compares a fresh calculation with the answers saved in a file.',
    'Agreement excludes missing, pending and skipped answers.',
    'XLSX changes count differences after an export and reopen in Khartoum.',
    'Review can also mean a file needs a link, a setting or a manual check.'
  ].entries())cell(t,i+11,3,text,{...left,bg:i%2?linen:cream},7);
  cell(t,16,0,'IDENTIFY A FILE',label,1);
  cell(t,16,3,'NEXT STEP',label,7);
  for(const [i,[a,b]] of [
    ['File 001 is your first input.','Open a copy in Khartoum. Choose Export → Excel compatibility.'],
    ['File names and values are omitted.','Check dates, links and calculation settings before changing formulas.']
  ].entries()){
    const style={...left,bg:i?linen:cream};
    cell(t,17+i,0,a,style,1);cell(t,17+i,3,b,style,7);
  }
  return t;
}
function help(report){
  const t=sheet('Guide',[170,738],[46,...Array(16).fill(36)],ink);
  cell(t,1,0,'Guide',headline);cell(t,1,1,'WHAT THE COUNTS MEAN',label);
  const lines=[
    ['Files','Use the input order to identify each workbook. Filter State to Review or Failed. First finding shows one reason.'],
    ['Checked','Formula cells with a saved answer that Khartoum could compare. Text, boolean and error codes match exactly.'],
    ['Numbers','Two numbers match within 1e-9 × max(1, |a|, |b|). Unavailable answers stay out of this comparison.'],
    ['Pending','Some manual calculations need F9. Iteration can depend on a previous result. Check calculation options.'],
    ['Skipped','The import check limits saved answers to 250,000 entries and eight million characters per file.'],
    ['Concealed','Changes in hidden sheets or protected cells count toward the total. The report never lists cell contents.'],
    ['Trailing spaces','A changed string may differ only at its end. Recheck shows trailing spaces with a dot.'],
    ['Warnings','The import reported a feature to review. Keep original files, especially those with macro projects.'],
    ['XLSX changes','In-memory export and reopen differences include values, formulas, array shapes and feature counts.'],
    ['Export notes','Open Export → Excel compatibility → Test XLSX for notices. Pending export values are counted in Export held.'],
    ['Inventory','Counts describe what Khartoum imported. Unsupported parts may be absent. Links counts unresolved source groups.'],
    ['No formulas','A file with no formula results to test can still have tables, drawings, formatting and print settings.'],
    ['Failed','Check file type, permissions, size and encryption. A blank count means the test did not reach that step.'],
    ['Scope','This checks local imports and exports. Confirm important edits, refresh behavior and layouts in Excel.'],
    ['App SHA-256',report.appSha256]
  ];
  lines.forEach(([a,b],i)=>{
    cell(t,i+2,0,a,{...i%2?dark:plum,...left});
    cell(t,i+2,1,b,{...left,bg:i%2?linen:cream,size:13});
  });
  return t;
}
function buildReport(data){
  return {name:'Excel file checks',index:0,sheets:[
    overview(),fileList(data.files,'Files','FileChecks',fields),
    fileList(data.files,'Inventory','FileInventory',inventory),help(data)
  ]};
}
async function inspectSummary(p,report){
  // Independently verify the saved summary in the native and reopened report.
  const actual=await p.evaluate(()=>seq(11).map(i=>{
    const c=model.getCell(0,4+i,2);
    return c?.type===1?Number(c.text):c?.text??null;
  }));
  const sum=key=>report.files.reduce((n,r)=>n+(r[key]||0),0);
  for(const [i,[,key]] of stats.entries()){
    const expected=key==='id'?report.files.length:key==='rate'?
      (sum('checked')?sum('matched')/sum('checked'):'n/a'):sum(key);
    const result=actual[i];
    assert(result===expected||typeof result==='number'&&Math.abs(result-expected)<1e-10,'Report summary B'+(i+4));
  }
}
module.exports={buildReport,inspectSummary,choices};
