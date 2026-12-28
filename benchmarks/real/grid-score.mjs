// Verify GRID's entire Excel reference set and keep only counts. The scorer,
// workbook grouping and skip rules all come from the pinned upstream checkout.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {resolve,join} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import recorded from './recorded.cjs';
import {addCase,orderedGroups,verifyGroups} from './grid-functions.mjs';

const {installed,sha}=recorded;
const dir=fileURLToPath(new URL('.',import.meta.url));
const receipt=resolve(dir,'../results/grid.json');
const adapter=()=>sha(readFileSync(join(dir,'grid-engine.mjs')));
const json=path=>JSON.parse(readFileSync(path,'utf8'));
const revision='7b6278e39e38453a0420d5c0b3786ca860f3064d';
const source='reports/grid-19.0.0';
const manifestHash='a690c8b1291030f1c959508bdab42d8db836f6fbef1cdd54ed6315c9455b17ff';
const excel='Microsoft Excel 16.0 (20527)';
// Worksheet cases with an Excel answer, after the upstream replay excludes
// one formula dropped by Excel. Files without any such cases are absent.
const inventory={
  ironcalc:[223,72689],libreoffice:[510,12060],univer:[474,5856],hyperformula:[357,4742],
  poi:[29,3182],gnumeric:[14,1969],'fast-formula-parser':[10,1470],'ironcalc-unit':[166,1789]
};
const sum=values=>values.reduce((a,b)=>a+b,0);
const countFields=['files','cases','pass','fail','unsupported','error','skip','counted'];
const rates=suites=>{
  const rows=Object.values(suites),total=Object.fromEntries(countFields.map(key=>[key,sum(rows.map(r=>r[key]))]));
  return {...total,pooled:total.pass/total.counted,meanOfSuites:sum(rows.map(r=>r.pass/r.counted))/rows.length};
};
function verify(r){
  assert.equal(r.revision,revision);
  assert.equal(r.oracle,excel);
  assert.equal(r.sourceManifestSha256,manifestHash);
  assert.equal(r.adapterSha256,adapter());
  assert.deepEqual(r.build,installed(),'The GRID report must use the installed app.');
  assert.equal(r.locale,'en-US');
  assert.equal(r.timeZone,'UTC');
  assert.equal(r.timeoutMs,60000);
  assert.match(r.chromium,/^\d+(\.\d+)+$/);
  assert.deepEqual(Object.keys(r.suites).sort(),Object.keys(inventory).sort());
  for(const [name,s] of Object.entries(r.suites)){
    assert.deepEqual([s.files,s.cases],inventory[name],name);
    for(const k of countFields)assert(Number.isSafeInteger(s[k])&&s[k]>=0,name+' '+k);
    assert.equal(s.pass+s.fail+s.unsupported+s.error,s.counted);
    assert.equal(s.counted+s.skip,s.cases);
  }
  assert.deepEqual(r.total,rates(r.suites));
  assert.equal(sum(Object.values(r.differences)),r.total.fail);
  assert.equal(sum(Object.values(r.exclusions)),r.total.skip);
  verifyGroups(r);
  return r;
}
const upstream=path=>import(pathToFileURL(resolve(path)).href);
const increment=(map,k)=>{assert(k);map[k]=(map[k]||0)+1};
const ordered=map=>Object.fromEntries(Object.entries(map).sort(([a],[b])=>a.localeCompare(b)));
// Compare the complete input identity, including Excel's side of a spill.
// The engine under test may spill where Excel has only a single cell.
function reference(row){
  const {apiaryVersion,apiaryValue,match,loadError,evalError,spill,...fields}=row;
  if(spill&&spill.excelRange.includes(':')){
    fields.spill={range:spill.excelRange,values:spill.excelValues};
  }
  return fields;
}
export async function collect(folder,smoke=false){
  const git=(...args)=>execFileSync('git',args,{encoding:'utf8'}).trim();
  assert.equal(git('rev-parse','HEAD'),revision,'Use GRID compatibility-v1.');
  assert.equal(git('status','--porcelain','--untracked-files=no'),'','Modified benchmark inputs.');
  const original=json(join(source,'manifest.json')),run=json(join(folder,'manifest.json'));
  assert.equal(sha(JSON.stringify(original)),manifestHash);
  assert.equal(run.replay.sourceManifestHash,manifestHash);
  assert.deepEqual(run.measurement,original.measurement);
  assert.deepEqual(run.catalogue,original.catalogue);
  assert.equal(run.engine.name,'khartoum');
  assert.equal(run.engine.hash,adapter(),'Adapter changed since replay.');
  const {options,version}=run.engine;
  const build=smoke?{appSha256:sha(readFileSync(process.env.KH_TEST_HTML||resolve(dir,'../../khartoum/Khartoum.html')))}:installed();
  assert.equal(options.appSha256,build.appSha256);
  assert.equal(version,build.appSha256.slice(0,12));
  assert.equal(options.recalculate,true);
  const {platform,architecture,node,locale,timeZone}=run.environment;
  assert.equal(locale,options.locale);
  assert.equal(timeZone,options.timeZone);
  const {PUBLIC_SUITES,scoreReport}=await upstream('src/score.ts');
  const {readCases,loadCatalogue}=await upstream('src/report.ts');
  const {classify}=await upstream('src/model/classify.ts');
  const {valuesMatch}=await upstream('src/compare.ts');
  const suites={},differences={},exclusions={},catalogue=loadCatalogue(),groups=new Map();
  const names=smoke?Object.keys(run.suites):PUBLIC_SUITES;
  assert(names.length>0);
  assert.deepEqual(Object.keys(run.suites).sort(),[...names].sort(),'Incomplete replay.');
  const score=smoke?null:scoreReport(folder,catalogue);
  for(const name of names){
    const manifest=run.suites[name],pinned=original.suites[name];
    assert.equal(manifest.fixtures,pinned.fixtures);
    assert.equal(manifest.commit,pinned.commit);
    const cases=where=>readCases(join(where,name+'.jsonl'));
    const expected=cases(source).filter(row=>!row.loadError&&!row.excelDroppedFormula);
    const actual=cases(folder);
    const files=new Set(actual.map(c=>c.file)).size;
    assert.deepEqual([files,actual.length],inventory[name],name);
    assert.deepEqual([manifest.files,manifest.cases],inventory[name],name);
    assert.equal(actual.length,expected.length);
    const counts={pass:0,fail:0,unsupported:0,error:0,skip:0,counted:0};
    for(const [i,c] of actual.entries()){
      assert.deepEqual(reference(c),reference(expected[i]),name+' case '+(i+1));
      assert.equal(c.oracleApp,excel);
      assert.equal(c.apiaryVersion,'khartoum@'+version);
      if(!c.loadError)assert.equal(c.match,valuesMatch(c.excelValue,c.apiaryValue,c.eps));
      const result=classify(c,catalogue);
      addCase(groups,catalogue,c.functions,result);
      counts[result.status]++;
      if(result.parity)counts.counted++;
      if(result.status==='fail')increment(differences,result.failKind);
      if(result.status==='skip')increment(exclusions,result.skipReason);
    }
    if(score)assert.deepEqual(counts,score.suites[name]);
    suites[name]={files,cases:actual.length,...counts};
  }
  const out={benchmark:'GRID Spreadsheet Benchmark compatibility-v1',revision,oracle:excel,
    sourceManifestSha256:manifestHash,adapterSha256:run.engine.hash,build,
    createdAt:run.createdAt,platform,architecture,node,locale,timeZone,chromium:options.chromium,
    timeoutMs:run.measurement.timeoutMs,total:rates(suites),suites,
    differences:ordered(differences),exclusions:ordered(exclusions),byFunction:orderedGroups(groups)};
  verifyGroups(out);
  return out;
}
if(fileURLToPath(import.meta.url)===resolve(process.argv[1]||'.')){
  const [arg,folder]=process.argv.slice(2);
  let result;
  if(arg==='--check')result=verify(json(receipt));
  else{
    assert(folder&&['--write','--smoke'].includes(arg),'Use --check, --smoke REPORT or --write REPORT.');
    result=await collect(resolve(folder),arg==='--smoke');
    if(arg==='--write')writeFileSync(receipt,JSON.stringify(verify(result),null,2)+'\n');
  }
  console.log('Khartoum against Excel',result.total);
}
