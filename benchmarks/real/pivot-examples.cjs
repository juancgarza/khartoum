// Untimed checks on publicly distributed teaching workbooks. The receipt
// contains hashes and counts only. Keep source workbooks in the ignored cache.
'use strict';
const assert=require('node:assert/strict');
const path=require('node:path');
const {unzipSync}=require('../../khartoum/web/node_modules/fflate');
const {root,sha,download,runExamples,checkCells,verifyCells}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.PIVOT_FILES||path.join(root,'benchmarks/.out/pivots'));
const examples=[
  ['contextures','86205093611b0cfd3d2c6f4a07c85afe36abdc91fe6e0352d20ecca25584b568',7,10],
  ['spreadsheetplanet','0ef075848acef517c4360b3545fcaa9e8d3ff0bed5418a8b878c9583d886f14d',6,6]
];
async function get(name){
  let bytes;
  if(name==='contextures'){
    const zip=await download('https://contextures.com/pivotsamples/excelgetpivotdataexamples.zip');
    assert.equal(sha(zip),'9c6b45770752e1415b0e22c3e4094084ca1c31691ba4494d2d3ba98c0fe71255');
    bytes=Buffer.from(unzipSync(zip)['excelgetpivotdataexamples.xlsx']);
  }else{
    const html=(await download('https://spreadsheetplanet.com/excel-functions/getpivotdata/')).toString();
    const link=html.match(/https:\/\/www\.dropbox\.com\/scl\/fi\/[^"'\s]+\/Excel-GETPIVOTDATA-Function-SpreadsheetPlanet\.xlsx[^"'\s]*/);
    if(!link)throw Error('The public example download link has changed.');
    const url=new URL(link[0].replaceAll('&amp;','&'));url.searchParams.set('dl','1');
    bytes=await download(url);
  }
  return bytes;
}
if(require.main===module)runExamples({suite:'pivots',folder,examples,get,check:checkCells,
  options:{pattern:'\\bGETPIVOTDATA\\s*\\(',pivots:true},
  verify:(name,data,reports,count)=>verifyCells(name,data,count,reports)})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
