'use strict';
const path=require('node:path');
const {root,download,runExamples,checkCells,verifyCells}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.FORECAST_FILES||path.join(root,'benchmarks/.out/forecasts'));
const examples=[
  ['planet','a37ef6d1aefbedb3a78617ab8b44e97e47de5d20cd79ffd27b274f82f72abe5d',40],
  ['planet1','57bf0b1d2b695cd5ac15c9cd60b2b620f2f69bc3c1902507a237431327f65e0e',17],
  ['planet2','351be0cc1c8e3fac8de08e4e7e580ecf5b41ea693a478ee5f7a711a79b3ef7f0',22],
  ['planet3','29dc360c869e7ce76439cbdb7b3fbc55ee8af4c38e2b23cb5deeddca80845dc3',27],
  ['trump','a26e5c375bc91228724f99e7b152e8902c1434821ab1f5edac0121339b1e1cd0',21],
  ['trump1','131c9aa48fc9ec6df9645bf68a5b4ae5316be223538841acb45d2a1e0a20b762',24],
  ['trump2','75c5beb754136563732e7ecd17e67c4dda132d402b9c6378cd83402462108d4e',12],
  ['trump3','3d28ea0584cd38ad8691e148886f936e368393b99a185193efbb3bd0bbb7f68d',30],
  ['walsh','8099d6cfe91662f30081f25571667630447d27721cef76973758f9ed038307d3',19]
];
async function get(name){
  if(name==='walsh')return download('https://raw.githubusercontent.com/Lewis-Walsh/Excel_Forecast.ETS/main/Forecast_ETS.xlsx');
  const host=name.startsWith('planet')?'spreadsheetplanet.com':'trumpexcel.com';
  const suffix=['-stat','','-seasonality','-confint'][Number(name.slice(-1))||0];
  const html=(await download('https://'+host+'/excel-functions/forecast-ets'+suffix+'/')).toString();
  const link=html.match(/href="(https:\/\/www\.dropbox\.com\/[^"]*?\.xlsx[^"]*)"/);
  if(!link)throw Error('The public example download link has changed.');
  const url=new URL(link[1].replaceAll('&amp;','&'));url.searchParams.set('dl','1');
  try{return await download(url)}
  catch{url.hostname='dl.dropboxusercontent.com';return download(url)}
}
if(require.main===module)runExamples({suite:'forecasts',folder,examples,get,check:checkCells,
  options:{pattern:'\\bFORECAST\\.ETS(?:\\.(?:STAT|CONFINT|SEASONALITY))?\\s*\\('},verify:verifyCells})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
