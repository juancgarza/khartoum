'use strict';
const assert=require('node:assert/strict');
const path=require('node:path');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.MODEL_FILES||path.join(root,'benchmarks/.out/models'));
const files={
  dax0:'Basic Pivot Example',
  dax1:'banding',
  dax3:'Training Database PowerPivot',
  dax9:'CALCULATE and Percentage',
  dax10:'Calculate on  seperate tables',
  dax6:'Linked Tables from excel to the data model',
  dax15:'HasOneValue vs Filter vs HasOneFilter',
  dax20:'SUMX (Simple)',
  dax21:'SUMX with difference between dates also AVERAGEX'
};
const examples=[
  ['dax0','755a8e6b30178d3735cd3885d0b2731e9689e19810343f07cac44f2bd583c928',22],
  ['dax1','000c5c187c095e3e49f29ab48ac86a4c880233db14d99c48b8b0fadb36054c7a',25],
  ['dax3','8286f3ed3c4244bafd8495c74ef53a6759a8315925a5069f1b2cc9e5227075ba',584],
  ['dax9','fb09b1357fc57cdb9b6dc5df14c9310c5c7aa51e9ca4bbce8e7b85b25d689821',4040],
  ['dax10','85f5671d03c0055e2f80bc90de9db84679f0c75166ad4f17bc53f16dce0d01e6',44],
  ['dax6','329bab280c13ac081da7904c352b8a93836aef4ed0a22e604f3e3fada0633b69',26],
  ['dax15','5f59fe521c0b5fc680011266a985ac0afafb74810835967bc2d918626c446cbd',55],
  ['dax21','0843027f04a8551929d07335a49210fb3bbe5bf309d0ed4cbd01ceb36d0a4a81',84],
  ['dax20','2bc00ec641739cb82b9e3511f14d0b9ef8c2f3487b139a04d7dddfccfd68723c',237]
];
const get=name=>download('https://www.computertutoring.co.uk/includes/powerpivot/'+encodeURIComponent(files[name])+'.xlsx');
function check({encoded,verbose}){
  const parts=unpackWorkbook(fromBase64(encoded)),sheets=new Map();
  // Before allocating the importer, remove all saved worksheet data. The
  // test reads the worksheets separately, only as an independent oracle.
  for(const file of Object.keys(parts))if(/^xl\/worksheets\/[^/]+\.xml$/.test(file)){
    sheets.set(file,parts[file]);delete parts[file];
  }
  const catalog=savedModel(Codec.zipSync(parts,{level:0}));
  const state=storageSelection(catalog).sort((a,b)=>b.count-a.count);
  const options=state.flatMap(s=>storageReports(catalog,state,s.table.name));
  // Use the broadest available selection. Ties prefer the main ledger.
  options.sort((a,b)=>b.metrics.size-a.metrics.size);
  if(!options.length)throw Error('No supported report in '+catalog.reports.length+' pivot layouts.');
  const report=options[0],{view,rows,cols,primary}=report;
  selectStorageReport(catalog,state,report);
  loadBook({name:'New workbook',sheets:[sheet('New',[])],index:0});
  const plan=storagePlan(catalog,state,primary,true,report);
  importStorage(catalog,plan);
  const index=book.index,top=current().freezeRows,left=current().freezeCols;
  const strings=descendants(xmlPart(parts,'xl/sharedStrings.xml',false),'si').map(sharedText);
  const cells=new Map(descendants(xmlPart(Object.fromEntries(sheets),report.path),'c').map(c=>[attr(c,'r'),c]));
  const cases=[],issues=[];
  for(const [i,y] of rows.entries())for(const [j,x] of cols.entries()){
    const address=ref(view.first[0]+x,view.first[1]+y);
    const c=cells.get(address),v=child(c,'v')?.textContent||'';
    const text=attr(c,'t')==='s'?strings[+v]:v;
    const type=text===''?'blank':attr(c,'t')==='s'?'string':'number';
    const formula=raw(j+left,i+top);
    if(!formula.startsWith('=IFERROR(CUBEVALUE('))throw Error('Expected a live model formula.');
    cases.push({address,type,text,x:j+left,y:i+top,formula});
  }
  function count(first,plain=false){
    let n=0;
    for(const {address,type,text,x,y,formula} of cases){
      const value=model.getCell(index,y+1,x+1);
      const ok=(plain||raw(x,y)===formula)&&(type==='blank'?value?.text===''&&value.type!==16:
        type==='number'?value?.type===1&&Math.abs(+value.text-Number(text))<=1e-9*Math.max(1,Math.abs(+text)):
        value?.type===2&&value.text===text);
      if(ok)n++;
      else if(first&&verbose&&issues.length<8)issues.push({address,type,actual:value?.type,got:value?.text,expected:text});
    }
    return n;
  }
  const spec=()=>JSON.stringify(book.dataModel,['table','links','from','field','key','measures','name','column','op','format','formula','language']);
  const matched=count(true),schema=spec();
  const output=unpackWorkbook(excelBytes());
  const target='xl/worksheets/sheet'+(index+1)+'.xml';
  const sheetDoc=xmlPart(output,target);
  for(const c of descendants(sheetDoc,'c'))if(child(c,'f'))child(c,'v')?.remove();
  savePart(output,target,sheetDoc);
  loadBook(fromExcel(Codec.zipSync(output,{level:0}),'Reopened'));
  const reopened=count(false);
  for(const {x,y,formula} of cases){
    const direct=/^=IFERROR\((CUBEVALUE\("(?:[^"]|"")*"(?:,"(?:[^"]|"")*")*\)),/i.exec(formula);
    if(!direct)throw Error('Expected a standalone CUBEVALUE call.');
    model.setUserInput(index,y+1,x+1,'='+direct[1]);
  }
  model.evaluate();
  const native=count(true,true);
  return {tables:plan.tabs.length,rows:plan.tabs.reduce((sum,t)=>sum+t.count,0),inputCells:plan.cells,
    measures:report.metrics.size,cases:cases.length,blanks:cases.filter(c=>c.type==='blank').length,
    text:cases.filter(c=>c.type==='string').length,matched,reopened,native,issues,
    stable:matched===native&&matched===reopened&&index===book.index&&spec()===schema};
}
function verify(name,{issues,...result},count){
  console.log(name,result.matched+'/'+result.cases,'including',result.blanks,'blanks and',result.text,'text,',
    result.inputCells,'input cells,',result.reopened,'matched on reopen,',result.stable?'stable':'changed');
  if(issues.length)console.log(issues);
  assert.equal(result.cases,count);
  return result;
}
if(require.main===module)runExamples({suite:'models',folder,examples,get,check,verify})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
