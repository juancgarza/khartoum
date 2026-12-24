// Rebuild from the MIT-licensed English metadata distributed with
// @ironcalc/workbook 0.9.1 (npm pack @ironcalc/workbook@0.9.1).
// Usage: node index-functions.cjs /path/to/extracted/package
// Extract only literal data. This never runs code from the UI package.
const fs=require('node:fs'),path=require('node:path');
const dir=process.argv[2];
const pkg=JSON.parse(fs.readFileSync(path.join(dir,'package.json')));
if(pkg.name!=='@ironcalc/workbook'||pkg.version!=='0.9.1')throw Error('Expected @ironcalc/workbook 0.9.1');
const s=fs.readFileSync(path.join(dir,'dist/ironcalc.js'),'utf8');
const start=s.indexOf('{\n\tabs: {'),end=s.indexOf('\n}, ',start);
const block=s.slice(start,end+2).replace(/^(\t+)(\w+): /gm,'$1"$2": ');
let data;
try{data=JSON.parse(block)}catch(e){
 console.error(e.message);
 const n=Number(e.message.match(/position (\d+)/)?.[1]);
 console.error(block.slice(n-120,n+180));process.exit(1)
}
if(Object.keys(data).length<300)throw Error('Unexpected function list');
const catalog=Object.fromEntries(Object.entries(data).map(([name,item])=>[name.toUpperCase(),[item.category,item.args.map(([arg,_,hint])=>[arg.endsWith('*')?'['+arg.slice(0,-1)+']':arg==='...'?'…':arg,hint]),item.description,item.examples[0]]]));
fs.writeFileSync('function-data.json','{\n'+Object.entries(catalog).map(([k,v])=>'  '+JSON.stringify(k)+': '+JSON.stringify(v)).join(',\n')+'\n}\n');
console.log(Object.keys(catalog).length+' function entries');
