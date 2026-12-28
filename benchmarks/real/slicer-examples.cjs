'use strict';
const path=require('node:path'),assert=require('node:assert/strict');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.SLICER_FILES||path.join(root,'benchmarks/.out/slicers'));
const examples=[
  ['slice0','b60377af448c6d3f3dbd3c2c76f21f7618a8fc0a9d566cc954aa859a93df7656',4,16],
  ['slice1','dbd0d68d636822bfa4bb8e44c84a36ed625ef7ea7999b20fe5be42135b4c3c33',2,4],
  ['slice2','dd84a54f16c5fbea457dd74909943b97f7931cb124698955cd2c86173a5af590',1,1]
];
async function get(name){
  if(name==='slice2')return download('https://docs.aspose.com/cells/java/create-slicer-to-excel-table/outputCreateSlicerToExcelTable.xlsx');
  const slug=name==='slice0'?'interactive-dashboard-excel':'connect-slicer-to-multiple-pivot-tables';
  const page=(await download('https://spreadsheetplanet.com/'+slug+'/')).toString();
  const link=page.match(/href="(https:\/\/www\.dropbox\.com\/[^"]*?\.xlsx[^"]*)"/);
  if(!link)throw Error('The public example download link has changed.');
  const url=new URL(link[1].replaceAll('&amp;','&'));url.searchParams.set('dl','1');
  try{return await download(url)}
  catch{url.hostname='dl.dropboxusercontent.com';return download(url)}
}
// Select the first member or first quarter in each of the public examples.
// Independently scan the unfiltered source rows and check every connected
// grand total before and after writing the new selection to SpreadsheetML.
function check({encoded,verbose}){
  const input=fromBase64(encoded);
  const open=file=>loadBook(fromExcel(file,'Example'));
  open(input);
  const controls=book.sheets.flatMap(s=>s.slicers||[]).length;
  const ids=book.slicerCaches.map(c=>c.name);
  const charts=book.sheets.flatMap(s=>s.plots||[]).filter(p=>p.pivot).length;
  let connections=0,cases=0,matched=0,reopened=0,chartChecks=0;
  const issues=[];
  for(const id of ids){
    open(input);
    const cache=book.slicerCaches.find(c=>c.name===id);
    const source=sliceData(cache),{items,lo}=sliceItems(cache),index=source.field(cache.field);
    const [l,t,r,d]=source.table?source.table.range:source.range;
    const included=[],period=cache.timeline?filterDateParts(lo):null;
    const from=period?excelDate(period[0]+'-01-01'):null,end=period?excelDate(period[0]+'-04-01'):null;
    for(let y=t+1;y<=d;y++){
      const v=source.cell(index,y)?.text||'';
      if(period?+v>=from&&+v<end:v.toUpperCase()===items[0].value.toUpperCase())included.push(y);
    }
    if(!included.length||included.length===d-t)throw Error('The filter needs a strict nonempty subset');
    const expected=[];
    for(const target of cache.reports||[]){
      const {view}=sliceReport(target);
      for(const [j,m] of view.values.entries()){
        const col=source.field(m.field);
        const data=included.map(y=>source.cell(col,y)).filter(c=>c&&c.text!=='');
        const nums=data.filter(c=>c.type===1).map(c=>+c.text);
        const sum=nums.reduce((a,b)=>a+b,0);
        const n=({SUM:sum,COUNT:data.length,AVERAGE:sum/nums.length})[m.aggregate];
        if(!Number.isFinite(n))throw Error('Unsupported comparison.');
        expected.push({target,j,n});
      }
    }
    connections+=cache.reports?.length||1;
    change(()=>setSliceSelection(cache,period?[]:[items[0]],period?[from,end]:null));
    const plots=book.sheets.flatMap(s=>(s.plots||[]).filter(p=>p.pivot).map(p=>({s,p})));
    const points=plots.filter(({p,s})=>expected.some(({target})=>target.name===p.pivot&&target.sheet===(p.sheet||s.name))).length;
    chartChecks+=points;cases+=(expected.length||1)+points;
    function count(){
      const c=book.slicerCaches?.find(c=>c.name===id);
      if(!c)return 0;
      if(cache.table){
        const excluded=model.filteredRows[source.i];
        const visible=seq(d-t).map(j=>t+1+j).filter(y=>!excluded.has(y));
        return Number(String(visible)===String(included));
      }
      let hits=0;
      for(const {target,j,n} of expected){
        const {tab,view}=sliceReport(target);
        const cell=model.getCell(book.sheets.indexOf(tab),view.range[3]+1,view.first[0]+1+j);
        if(cell?.type===1&&Math.abs(+cell.text-n)<=1e-8*Math.max(1,Math.abs(n)))hits++;
        else if(verbose)issues.push({id,j,type:cell?.type});
      }
      for(const s of book.sheets)for(const p of s.plots||[]){
        const result=expected.find(({target})=>target.name===p.pivot&&target.sheet===(p.sheet||s.name));
        if(!result)continue;
        const numbers=plotData(s,p).series[0].data;
        const sum=numbers.reduce((a,b)=>a+b,0);
        if(Math.abs(sum-result.n)<=1e-8*Math.max(1,Math.abs(result.n)))hits++;
        else if(verbose)issues.push({id,pivot:p.pivot,points:numbers.length});
      }
      return hits;
    }
    matched+=count();open(excelBytes());reopened+=count();
  }
  return {controls,connections,charts,chartChecks,cases,matched,reopened,stable:matched===reopened&&ids.length===book.slicerCaches.length,issues};
}
function verify(name,{issues,...r},controls,connections){
  console.log(name,r.controls+' controls',r.connections+' connections',r.matched+'/'+r.cases,'results',r.reopened+' on reopen');
  if(issues.length)console.log(JSON.stringify(issues));
  assert.equal(r.controls,controls);assert.equal(r.connections,connections);
  assert.equal(r.charts,({slice0:3,slice1:2,slice2:0})[name]);assert.equal(r.chartChecks,r.charts*r.controls);
  return r;
}
if(require.main===module)runExamples({suite:'slicers',folder,examples,get,check,verify})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
