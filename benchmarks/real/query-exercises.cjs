// Public Power Query solutions with workbook-local sources. Record filenames,
// content hashes and counts only. Downloads require an explicit flag.
'use strict';
const path=require('node:path');
const {root,download,runExamples}=require('./excel-examples.cjs');
const {check,verify,verifyPositions}=require('./query-examples.cjs');
const folder=path.resolve(process.env.QUERY_EXERCISES||path.join(root,'benchmarks/.out/query-exercises'));
const base='https://raw.githubusercontent.com/summerofgeorge/olt-intro-to-excel-power-query/d552882630cb524c7ed45916f668362a041aecce/';
const examples=[
  ['Exercise16','27ea941acc28811d54d6c800a23ca6f6ae1de7a8a8bb60d4a71c3d3f279b9fc8',2,2,2,39,'4-transforming-rows/office-rsvps-solution.xlsx'],
  ['Exercise18','0c249dc84df1d62e7c2f4ecbbd419781cf6c1d7bd9342727a3122f584962797c',1,1,0,0,'4-transforming-rows/regional-sales-solution.xlsx'],
  ['Exercise20','d3960b41e0ccbd6a53929c29e1675f6713a2a35f60e95b84c954121425b72231',2,2,2,48,'4-transforming-rows/state-populations-solution.xlsx'],
  ['Exercise25','8ebe396bd9da83120286711c5a7ab7c295f251c1347d7e12c2ff911757459949',1,1,1,2750,'5-transforming-columns-i/dvdrentals-solutions.xlsx'],
  ['Exercise27','9c4fad731e00b67b2fb8bf9f714b960dd292b19946d47647b80a2c8c3257bdf4',1,1,1,14552,'5-transforming-columns-i/orders-solutions.xlsx'],
  ['Exercise33','8be6df49c5b913e3b536858647cea1e7bce7250bc95310c0db886da6c231d68f',1,1,1,1785,'6-transforming-columns-ii/6-a-transforming-columns/population-densities-solution.xlsx'],
  ['Exercise35','9772625b5178dd5a72744a0616a81383bc204a286bcef68731cbc01a459bb418',1,1,0,0,'6-transforming-columns-ii/6-a-transforming-columns/wholesale-customers-solutions.xlsx'],
  ['Exercise101','653f1659c118606671b201071522875e6677e7ecd6918d9f476660d9f5c2496c',4,4,0,0,'7-vlookup-meet-join/7-b-vlookup-beyond-basics/championships-demo-solution.xlsx'],
  ['Exercise103','0ada1cfc59a33f50210a4501590e6f3373d30a7897b1cc7732dec9f685366ea0',4,4,2,216,'7-vlookup-meet-join/7-b-vlookup-beyond-basics/championships-drill-solution.xlsx'],
  ['Exercise105','19c5b8de39309e8c37511c5b175c9fdea5db0a0496a1816aa642f6d7c492e719',3,3,1,30,'7-vlookup-meet-join/7-b-vlookup-beyond-basics/office-employees-solution.xlsx'],
  ['Exercise107','d9ac2d7e67f56cee049ce73d163cc9766a2ba0503de4df04f8848eb2cd9f7643',3,3,1,250,'7-vlookup-meet-join/7-b-vlookup-beyond-basics/states-solution.xlsx'],
  ['Exercise111','80ecafc1084662ba1f57c60107359cbd0292fad7ba5d879fe1ce9a39c524277f',1,1,1,2052,'8-bonus/census-populations-solution.xlsx'],
];
async function get(name){
  const entry=examples.find(row=>row[0]===name).at(-1);
  return download(base+entry.split('/').map(encodeURIComponent).join('/'));
}
if(require.main===module)runExamples({suite:'query-exercises',folder,examples,get,check,verify,accept:verifyPositions,
  options:{saveNative:!!process.env.QUERY_BOOKS_OUT}})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
