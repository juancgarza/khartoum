'use strict';
const path=require('node:path');
const {root,download,runExamples,checkCells,verifyCells}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.CUBE_FILES||path.join(root,'benchmarks/.out/cubes'));
const names=['cuberankedmember','cubevalue','cubeset','cubesetcount','cubemember'];
const examples=[
  ['cube0','9d7aee4acb5e65d4b82538595cb1dbb81d3149a317ffee7616192977bb7c768b',43],
  ['cube1','7a9f513a9d9a5fcdcede7e6c10f5e84c9c0998807bf5bdafaf50dacf3dce36fe',6],
  ['cube2','0c18ccee039b4f9b6bd960d3304c1c45b022f3ccc54e641e329d9d7a123d3d74',35],
  ['cube3','35cdef87d49c82c939ef8867f04cf8f0cbd4d679a666b416c23c356940926934',18],
  ['cube4','806834f5a462056ab4fb2165e598adc3d1df4362a1e16a2c563ada2056c3c2b4',26]
];
async function get(name){
  const slug=names[+name.slice(4)];
  const page=(await download('https://trumpexcel.com/excel-functions/'+slug+'/')).toString();
  const link=page.match(/href="(https:\/\/www\.dropbox\.com\/[^"]*?\.xlsx[^"]*)"/);
  if(!link)throw Error('The public example download link has changed.');
  const url=new URL(link[1].replaceAll('&amp;','&'));url.searchParams.set('dl','1');
  try{return await download(url)}
  catch{url.hostname='dl.dropboxusercontent.com';return download(url)}
}
if(require.main===module)runExamples({suite:'cubes',folder,examples,get,check:checkCells,
  options:{pattern:'\\bCUBE[A-Z]+\\s*\\(',cubes:true},verify:verifyCells})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
