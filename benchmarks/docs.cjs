// Keep the public tables tied to the same samples as the app and film.
'use strict';
const fs=require('node:fs'),path=require('node:path'),assert=require('node:assert/strict');
const real=require('./results/verified.json');
const controls=require('./results/engines.json');
const browser=require('./results/browser.json');
const {stats}=require('./run.cjs');
const {summary:s}=real;
const names={khartoum:'Khartoum',calc:'LibreOffice Calc',hyperformula:'HyperFormula'};
const ids=Object.keys(names);
const count=n=>n.toLocaleString('en-US');
const time=x=>x.toFixed(x<1?3:2);
const pair=({median,p95},p)=>[median,p95].map(n=>n.toFixed(p)).join(' / ');
const tables={};
const line=a=>'| '+a.join(' | ')+' |';
tables.real=ids.map(e=>line([names[e],s.coverage[e].files,count(s.coverage[e].formulas),
  pair(s.times.load[e],3),pair(s.times.edit[e],3)])).join('\n');
const misses=c=>c.formulas-c.checks.engines.khartoum.matched;
tables.differences=real.cases.filter(c=>c.checks&&misses(c)).sort((a,b)=>misses(b)-misses(a)).map(c=>{
  const {counts,sharedOther,khartoumFunctions}=c.checks.overlap;
  return line([c.id,count(c.formulas),misses(c),counts.none||0,sharedOther,khartoumFunctions.join(', ')||'—']);
}).join('\n');
tables.sizes=Object.values(s.groups).flatMap(g=>['load','edit'].map(op=>
  line([g.label,op,g[op].files,...ids.map(e=>g.times[op][e].median.toFixed(3))]))).join('\n');
tables.cases=[
  ['35742','Horse show awards','load','IF and SUM'],
  ['50916','Seven-day school timetable','edit','INDEX and MATCH'],
  ['47766','Annual production bonuses','edit','SUMIFS and VLOOKUP'],
  ['46121','Monthly expenses','load','Full-column SUMIFS'],
  ['48921','Trim numeric codes','load','LEN and RIGHT']
].map(([id,name,op,formula])=>{
  const c=real.cases.find(x=>x.id===id);
  return line([id,name,formula,count(c.formulas),op==='load'?'Load':c.checks.changed+' results change',
    ...ids.map(e=>time(stats(c.times[e][op]).median))]);
}).join('\n');
tables.controls=controls.workload.flatMap(w=>ids.map(e=>line([w.kind==='numeric'?'Numeric':'Text + IF',
  count(w.rows),names[e],...['load','edit','fanout'].map(k=>pair(controls.engines[e].summary[w.id][k],2))]))).join('\n');
tables.browser=browser.results.map(r=>line([count(r.filled),pair(r.summary.load,1),pair(r.summary.edit,1),
  count(r.rows*2),pair(r.summary.spill,1)])).join('\n');
const rounds=real.engines.khartoum.sessions;
tables.rounds=rounds.map(({order,repeats},i)=>{
  const ms=['load','edit'].flatMap(op=>ids.map(e=>time(stats(real.cases.filter(r=>r.times?.[e][op])
    .map(r=>stats(r.times[e][op].slice(i*repeats,(i+1)*repeats)).median)).median)));
  return line([i+1,order.map(k=>names[k]).join(' → '),...ms]);
}).join('\n');
const file=path.resolve(__dirname,'README.md');
const original=fs.readFileSync(file,'utf8');
let result=original;
for(const [key,table] of Object.entries(tables)){
  const start='<!-- '+key+' -->',finish='<!-- /'+key+' -->';
  const a=result.indexOf(start),b=result.indexOf(finish);
  assert(a>0&&b>a,key);
  const header=result.slice(a+start.length,b).trim().split('\n').slice(0,2);
  assert(header[1].startsWith('|--'));
  result=result.slice(0,a+start.length)+'\n\n'+header.join('\n')+'\n'+table+'\n\n'+result.slice(b);
}
if(process.argv.includes('--write'))fs.writeFileSync(file,result);
else assert(result===original,'Regenerate the tables with node docs.cjs --write');
console.log('Verified all',Object.keys(tables).length,'report tables.');
