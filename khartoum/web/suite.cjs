// Run each file with an isolated browser profile and report every failure.
const {spawnSync}=require('node:child_process');
const suites=['test','blood','parity','scale','editing','formatting','analysis','formulas','macros','storage','excel','charts','xlsx-charts','database','vault','objects','transfers','parameters','live','workspace','save-path','s3-select','appearance','connections','print','portable','demo','compare','groups','accessibility'];
const selected=process.argv.slice(2);
const chosen=selected.length?selected:suites;
const failures=[];
for(const name of chosen){
  if(!suites.includes(name))throw Error('Unknown test '+name);
  const start=Date.now();
  const result=spawnSync(process.execPath,[name+'.cjs'],{stdio:'inherit',cwd:__dirname,timeout:180000});
  if(result.status!==0){failures.push(name);if(result.error)console.error(result.error.message)}
  console.log(name+' finished in '+((Date.now()-start)/1000).toFixed(1)+'s');
}
console.log(chosen.length-failures.length+' of '+chosen.length+' browser suites passed');
if(failures.length){console.error('Failed suites',failures.join(', '));process.exitCode=1}
