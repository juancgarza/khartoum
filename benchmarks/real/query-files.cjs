// Six distinct solution files plus the seven files selected as inputs.
// Chapter07Sample1 and Chapter06Sample1 are byte-for-byte identical.
'use strict';
const path=require('node:path');
const {root,download,source,runExamples}=require('./excel-examples.cjs');
const {check,verify,verifyPositions}=require('./query-examples.cjs');
const folder=path.resolve(process.env.QUERY_FILE_INPUTS||path.join(root,'benchmarks/.out/query-files'));
const apress='https://raw.githubusercontent.com/Apress/data-mash-w-microsoft-excel-using-power-query-and-m/419f75fe569548122c808164a0f5fc26570be749/';
const course='https://raw.githubusercontent.com/summerofgeorge/olt-intro-to-excel-power-query/d552882630cb524c7ed45916f668362a041aecce/';
const inputs=[
  ['CarSalesDataForQueries.xlsx','15a675563169570d1e36d72a1ce02592dbebbb066f01c3b0a81d9bc8e0fb5b03',apress+'CarSalesDataForQueries.xlsx'],
  ['CarSalesDataForReports.xlsx','c06f9b7a5a16ac256c874ef0fcbbffa40506fcad2ead03ec52744d6436d10063',apress+'CarSalesDataForReports.xlsx'],
  ['BrilliantBritishCars.xlsx','a51272252449a7a6cfc2157b10902ad5c3d5bfd0a47996f3c0a3083c173bff50',apress+'BrilliantBritishCars.xlsx'],
  ['hof_inducted.csv','679dcec64d6f277a5514c6d69c814e1e532d0d13e7f6606a06610aea5e31f21e',course+'6-transforming-columns-ii/6-b-appending-tables/hof_inducted.csv'],
  ['hof_not_inducted.csv','cdc3d0d2e204d9307dfaba9860a82936c53309a42cd3cc81804aac491d3f824a',course+'6-transforming-columns-ii/6-b-appending-tables/hof_not_inducted.csv'],
  ['oscars_no.csv','e75723c32f5b7e50af965aeb4d6d9fc98412afedb1d3247c80b94f2359fffdc9',course+'6-transforming-columns-ii/6-b-appending-tables/oscars_no.csv'],
  ['oscars_yes.csv','8e2edecfaecf16ea8bc8ca08d55abba8b547b69b4d1a2234c1950c090b20dc43',course+'6-transforming-columns-ii/6-b-appending-tables/oscars_yes.csv'],
];
const examples=[
  ['Reports','15a675563169570d1e36d72a1ce02592dbebbb066f01c3b0a81d9bc8e0fb5b03',6,6,6,11553,apress+'CarSalesDataForQueries.xlsx',['CarSalesDataForReports.xlsx']],
  ['Chapter06','89c93ce4d452be61208f22af601d0e6f18e13fa3781eb0eca038b87ec3400ed7',1,1,1,9597,apress+'Chapter06Sample1.xlsx',['BrilliantBritishCars.xlsx']],
  ['Chapter10','d9fa3fac4f4667d0c96c6ba6a51fe671d83c885a13071ad1664c30d5f33dc94d',6,6,6,11553,apress+'Chapter10Sample1.xlsx',['CarSalesDataForQueries.xlsx']],
  ['Parameters','3ca83d3d5394e507e4317b78cbb4a3838a4e61a8d5678c2069232edd38bff058',12,6,6,14746,apress+'ParamatersExample.xlsx',['CarSalesDataForReports.xlsx']],
  ['HallOfFame','a516397671dbf68bf4418ea55e6c8263a149bc50fc871d45cdcab6b4ecd5a6c9',3,3,1,37719,course+'6-transforming-columns-ii/6-b-appending-tables/hof_append_solution.xlsx',['hof_inducted.csv','hof_not_inducted.csv']],
  ['Oscars','b1c2c61b6558be831c5863013282641b3d65975973c300b10b44ecdab39f7b06',3,3,2,44232,course+'6-transforming-columns-ii/6-b-appending-tables/oscars_append_solution.xlsx',['oscars_no.csv','oscars_yes.csv']],
];
const get=name=>download(examples.find(r=>r[0]===name)[6]);
async function options(name){
  const picked=[];
  for(const filename of examples.find(r=>r[0]===name)[7]){
    const [,sha,url]=inputs.find(r=>r[0]===filename);
    picked.push({name:filename,bytes:await source(folder,filename,sha,()=>download(url),'')});
  }
  return {saveNative:!!process.env.QUERY_BOOKS_OUT,picked};
}
function inputHashes(name){
  return examples.find(r=>r[0]===name)[7].map(filename=>inputs.find(r=>r[0]===filename)[1]);
}
if(require.main===module)runExamples({suite:'query-files',folder,examples,get,check,options,accept:verifyPositions,
  verify:(name,data,...counts)=>({...verify(name,data,...counts),inputs:inputHashes(name)})})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples,inputHashes};
