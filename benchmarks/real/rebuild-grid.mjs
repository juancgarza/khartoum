// Compare two trusted Khartoum builds on GRID inputs without scoring either
// against Excel. No timing or compatibility receipt is written by this test.
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
import {readFile} from './grid-engine.mjs';

const fromWeb=createRequire(new URL('../../khartoum/web/package.json',import.meta.url));
const {chromium}=fromWeb('playwright-core');

const [original,rebuilt]=process.argv.slice(2);
assert(original&&rebuilt&&process.env.GRID_ROOT,
  'Set GRID_ROOT to the pinned checkout and pass the paths of two trusted Khartoum HTML builds.');
const root=resolve(process.env.GRID_ROOT);
const args=[original,rebuilt].map(file=>resolve(file));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const hashes=()=>args.map(file=>sha(readFileSync(file)));
const before=hashes();
const receipt=JSON.parse(readFileSync(new URL('../results/grid.json',import.meta.url),'utf8'));
const git=(...args)=>execFileSync('git',args,{cwd:root,encoding:'utf8'}).trim();
assert.equal(git('rev-parse','HEAD'),receipt.revision);
assert.equal(git('status','--porcelain','--untracked-files=no'),'','Modified GRID checkout');
const source=join(root,'reports/grid-19.0.0');
const manifest=JSON.parse(readFileSync(join(source,'manifest.json'),'utf8'));
assert.equal(sha(JSON.stringify(manifest)),receipt.sourceManifestSha256);
const upstream=file=>import(pathToFileURL(join(root,'src',file)).href);
const {caseGroups}=await upstream('report.ts');
const {areaRefs,spillArea}=await upstream('model/spill.ts');

const views=[];
async function close(){
  for(const view of views.splice(0))await view.browser.close();
}
async function open(){
  for(const file of args){
    // Both applications can compile WebAssembly at the same time. Allow a
    // slow local build more startup time than the single-engine replay.
    const browser=await chromium.launch({executablePath:process.env.CHROME,timeout:120000});
    const view={browser,errors:[]};
    views.push(view);
    const page=view.page=await browser.newPage({offline:true,locale:'en-US',timezoneId:'UTC'});
    page.setDefaultTimeout(120000);
    page.on('pageerror',error=>view.errors.push(String(error)));
    page.on('request',request=>{
      if(/^https?:/.test(request.url()))view.errors.push('Attempted network access');
    });
    await page.clock.setFixedTime(new Date('2026-12-28T06:00:00Z'));
    await page.goto(pathToFileURL(file).href);
    await page.waitForFunction(()=>window.khartoumReady);
  }
}

const totals={files:0,cases:0,spillCells:0,valueDifferences:0,rangeDifferences:0};
console.log('Comparing app hashes',...before);
try{
  for(const [suite,expected] of Object.entries(receipt.suites)){
    let count=0,files=0;
    for await(const [name,rows] of caseGroups(join(source,suite+'.jsonl'))){
      const cells=rows.filter(row=>!row.loadError&&!row.excelDroppedFormula);
      if(!cells.length)continue;
      const checks=[...cells];
      for(const cell of cells)if(cell.spill){
        for(const row of areaRefs(spillArea(cell.ref,cell.spill.excelRange))){
          for(const ref of row)if(ref!==cell.ref)checks.push({sheet:cell.sheet,ref});
        }
      }
      if(!views.length)await open();
      const fixture=join(root,'suites',suite,'excel',name.replace(/\.xls$/,'.xlsx'));
      const first=await readFile(views[0],fixture,checks);
      const second=await readFile(views[1],fixture,checks);
      for(const cell of checks){
        const same=Object.is(first(cell),second(cell));
        const size=first.spillRange(cell)===second.spillRange(cell);
        if(!same)totals.valueDifferences++;
        if(!size)totals.rangeDifferences++;
        if((!same||!size)&&totals.valueDifferences+totals.rangeDifferences<=10){
          console.error(suite,name,cell.sheet,cell.ref,same?'spill range':'value');
        }
      }
      count+=cells.length;
      files++;
      totals.spillCells+=checks.length-cells.length;
      // Keep the browser's memory bounded on a long verification run.
      if((totals.files+files)%300===0)await close();
    }
    assert.equal(files,expected.files,suite);
    assert.equal(count,expected.cases,suite);
    totals.files+=files;
    totals.cases+=count;
    console.log(suite,files,'files,',count,'cases');
  }
}finally{await close()}
assert.deepEqual(hashes(),before,'App changed during comparison.');
assert.equal(totals.files,receipt.total.files);
assert.equal(totals.cases,receipt.total.cases);
console.log('Rebuild comparison',totals);
assert.equal(totals.valueDifferences+totals.rangeDifferences,0);
