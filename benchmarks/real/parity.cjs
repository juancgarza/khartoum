// Untimed release verification. The default needs existing, pinned test
// files. No writes to the published multi-engine study.
'use strict';
const {spawnSync}=require('node:child_process');
const args=process.argv.slice(2);
const parts=['imports','recalculate','fixtures','summary'];
const selected=args.filter(x=>x!=='--download');
if(selected.some(x=>!parts.includes(x)))throw Error('Choose one or more of '+parts.join(', '));
const use=key=>!selected.length||selected.includes(key);
function run(name,...options){
  console.log('\n'+name+' '+options.join(' '));
  const res=spawnSync(process.execPath,[name+'.cjs',...options],{cwd:__dirname,stdio:'inherit'});
  if(res.error)throw res.error;
  if(res.status!==0)process.exit(res.status||1);
}
if(use('imports')){
  if(process.env.COUNT||process.env.START)throw Error('Unset COUNT and START for the 400-file verification.');
  run('open','latest-opened');
  run('retention','--current');
  run('structure','--receipt');
}
if(use('recalculate')){
  run('recalculate');
  run('extended');
  run('extended','--additional');
  run('extended','--saved-links');
  run('extended','--all');
  run('recheck');
}
if(use('fixtures')){
  const options=['--receipt',...args.includes('--download')?['--download']:[]];
  for(const name of ['summary','pivot','forecast','whatif','spark','format','number','image','cube','slicer','solver',
    'review','query','nonlinear','chart','calculated','model','date','text','advanced','office','control','drawing'])
    run(name+'-examples',...options);
  run('query-exercises',...options);
  run('query-files',...options);
  run('excel-functions',...options);
}
if(use('summary'))run('check-parity','--write');
