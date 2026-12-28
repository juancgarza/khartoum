// Rebuild a count-only audit for the installed release. No third-party
// spreadsheet, cell content, formula text, or benchmark timing in this file.
'use strict';
const fs=require('node:fs'),path=require('node:path'),assert=require('node:assert/strict');
const {installed,sha}=require('./recorded.cjs');
const {cohorts,other,totals}=require('./cohorts.cjs');
const baseline=require('../results/verified.json');
const root=path.join(__dirname,'..'),output=path.join(root,'results/parity.json');
const read=name=>JSON.parse(fs.readFileSync(path.join(root,'.out/verified',name+'.json'),'utf8'));
const build=installed(),groups=['screened',...cohorts,...other];
const sum=(rows,key)=>rows.reduce((n,r)=>n+r[key],0);
const count=(rows,test)=>rows.filter(test).length;
const int=(x,max=Number.MAX_SAFE_INTEGER)=>assert(Number.isSafeInteger(x)&&x>=0&&x<=max,'Invalid count');
const selected=(row,keys)=>Object.fromEntries(keys.map(k=>[k,row[k]]));
const numbers=(r,keys)=>{for(const k of keys)int(r[k]);return selected(r,keys)};
const digest=/^[a-f0-9]{64}$/;

function collect(){
  const original=read('latest-opened'),retained=read('latest-retention');
  const all=read('all-formulas'),linked=read('additional-saved-links'),api=read('recalculated-MDY');
  const follow=read('recheck');
  for(const run of [original,retained,all,linked,api,follow]){
    assert.equal(run.sha256,baseline.dataset.sha256);
    assert.equal(run.wasmSha256,build.wasmSha256);
    if(run!==api){
      assert.equal(run.appSha256,build.appSha256);assert.equal(run.chromium,all.chromium);
    }
    if(run.dateOrder)assert.equal(run.dateOrder,'MDY');
  }
  assert.equal(all.language,'en');assert.equal(linked.language,'en');
  assert.equal(all.snapshots,false);assert.equal(linked.snapshots,true);
  // Check that the independent runs of the narrow strata agree with the
  // full population. Never choose the best result from different settings.
  for(const [label,subset] of [['extended',cohorts],['additional',other]]){
    const split=read(label);
    for(const k of ['sha256','wasmSha256','appSha256','chromium','language','dateOrder','snapshots'])assert.equal(split[k],all[k]);
    assert.deepEqual(split.cases,all.cases.filter(r=>subset.includes(r.cohort)));
  }
  const pick=(run,id)=>run.cases.find(row=>row.id===id);
  for(const data of [original,retained])assert.equal(Object.keys(data.cases).length,400);
  assert.deepEqual([all.cases.length,linked.cases.length,api.cases.length],[292,31,126]);
  const cases=baseline.cases.map(({id,formulas,excluded,numericEdit})=>{
    const o=original.cases[id],r=retained.cases[id];
    assert.equal(o.status,'opened',id);assert.equal(r.stage,'complete',id);
    const open=numbers(o,['tabs','sourceCount','errorCount','warnings']);
    const save={tabs:r.tabs,...numbers(r,['source','present','text','total'])};
    if(formulas)Object.assign(save,numbers(r,['stable','altered','recomputed','controlFormulas',
      'iterationCells','pendingCells','markerResults','iterationChanges']));
    const row={id,open,save};
    if(!excluded){
      int(o.agreed,formulas);open.agreed=o.agreed;
      const q=pick(api,id);int(q.matched,formulas);
      assert.equal(q.reset,numericEdit,id+' edit replay');
      row.api=q.matched;row.reset=q.reset;
      assert.equal(q.difference,q.matched-baseline.cases.find(c=>c.id===id).checks.engines.khartoum.matched);
    }
    if(formulas){
      const f=pick(all,id);
      assert.equal(f.cohort,excluded??'screened');
      row.calculation=numbers(f,['live','matched','spills','shape']);
      if(other.includes(excluded)){
        const s=pick(linked,id);
        for(const k of ['cohort','formulas','cached','live','spills','shape'])assert.equal(s[k],f[k]);
        row.snapshots=numbers(s,['matched','reconnected']);
      }
    }
    return row;
  });
  assert.equal(api.summary.resets,count(cases,r=>r.reset));
  const rechecks=follow.cases;
  return {...build,dataset:all.sha256,chromium:all.chromium,settings:{dateOrder:'MDY',language:'en'},rechecks,cases};
}

function summarize({cases,rechecks}){
  assert.deepEqual(cases.map(r=>r.id),baseline.cases.map(r=>r.id));
  const rows=[],links=[],api=[];
  for(const [i,item] of cases.entries()){
    const {formulas,cached,sheets,excluded,numericEdit}=baseline.cases[i];
    const {open:o,save:s,calculation:c,snapshots:link}=item;
    assert.deepEqual([o.tabs,o.sourceCount,s.source,s.tabs,s.total,s.present],[sheets,formulas,formulas,true,formulas,formulas],item.id);
    int(o.errorCount);int(o.warnings);int(s.text,formulas);
    if(!excluded){
      int(o.agreed,formulas);int(item.api,formulas);
      assert.equal(item.reset,numericEdit,item.id);
      api.push({formulas,matched:item.api,agreed:o.agreed,reset:Number(item.reset)});
    }else assert.equal(item.api??item.reset,undefined);
    assert.equal(!!c,formulas>0);
    assert.equal(!!link,other.includes(excluded));
    if(!c)continue;
    assert.equal(s.altered,formulas);assert.equal(s.controlFormulas,formulas);
    int(s.recomputed,formulas);int(s.stable,formulas);
    int(s.iterationCells,formulas);int(s.pendingCells,formulas);int(s.markerResults,formulas);
    int(s.iterationChanges,Math.min(s.iterationCells,formulas-s.recomputed));
    int(c.live,formulas);int(c.matched,cached);int(c.spills,formulas);int(c.shape,c.spills);
    const row={cohort:excluded??'screened',formulas,cached,...c,reconnected:0};
    rows.push(row);
    if(link){
      int(link.matched,cached);int(link.reconnected);
      links.push({...row,...link});
    }
  }
  assert.equal(rows.length,292);assert.equal(links.length,31);assert.equal(api.length,126);
  assert.equal(rechecks.length,8);
  assert.equal(new Set(rechecks.map(r=>r.id)).size,rechecks.length);
  const troubleshooting={previewed:0,dates:0,snapshots:0,local:0,trailing:0,restored:0};
  for(const {id,action,before,preview,after,edits,restored,dateTrial} of rechecks){
    const row=cases.find(r=>r.id===id),source=baseline.cases.find(r=>r.id===id);
    assert.deepEqual([before.checked,before.matched],[source.cached,row.calculation.matched],id);
    assert.deepEqual(restored,before,id+' original results restored');
    assert.equal(after.checked,before.checked);
    for(const item of [before,after]){
      int(item.matched,item.checked);
      assert.equal(item.changes,item.checked-item.matched);
      assert.equal(item.held+item.unavailable+item.regressed,0);
      int(item.trailing,item.changes);
    }
    assert.equal(before.improved,0);
    assert.equal(after.improved,after.matched-before.matched);
    assert.equal(edits,action==='Trailing spaces'?0:1);
    troubleshooting.restored+=edits;
    if(action==='Trailing spaces'){
      assert.equal(after.changes,after.trailing);
      assert.deepEqual(after,before);
      troubleshooting.trailing+=after.trailing;
    }else{
      assert.equal(after.changes,0,id+' guided recheck');
      if(action==='Saved source'){
        assert.equal(after.matched,row.snapshots.matched);
        troubleshooting.snapshots+=after.improved;
      }else if(action==='Local table')troubleshooting.local+=after.improved;
      else{
        assert(['Day first','Spanish calendar'].includes(action));
        assert.deepEqual(preview,after,id+' region preview');
        assert.deepEqual(dateTrial,{calendar:action==='Spanish calendar'?'es':'en',dateOrder:action==='Day first'?'DMY':'MDY',
          checked:before.checked,matched:after.matched,improved:after.improved,regressed:0,current:before.matched,settings:20},id+' agent trial');
        troubleshooting.previewed++;
        troubleshooting.dates+=after.improved;
      }
    }
  }
  const saved=cases.map(r=>r.save),checked=cases.filter(r=>r.calculation).map(r=>r.save);
  return {
    opened:cases.length,sheets:sum(cases.map(r=>r.open),'tabs'),troubleshooting,withWarnings:count(cases,r=>r.open.warnings>0),
    roundTrip:{complete:saved.length,locations:sum(saved,'present'),unchangedText:sum(saved,'text'),
      stable:sum(checked,'stable'),changedCaches:sum(checked,'altered'),sameAfterReplacement:sum(checked,'recomputed'),
      iterationCells:sum(checked,'iterationCells'),iterationChanges:sum(checked,'iterationChanges'),
      pendingCells:sum(checked,'pendingCells'),markerResults:sum(checked,'markerResults')},
    screened:{files:api.length,formulas:sum(api,'formulas'),apiMatched:sum(api,'matched'),
      apiComplete:count(api,x=>x.matched===x.formulas),editResets:sum(api,'reset'),
      importedMatched:sum(api,'agreed'),importedComplete:count(api,x=>x.agreed===x.formulas)},
    recalculation:totals(rows),savedLinks:totals(links),
    strata:Object.fromEntries(groups.map(k=>[k,totals(rows.filter(r=>r.cohort===k))]))
  };
}

const suites=['summaries','pivots','forecasts','data-tables','scenarios','sparklines',
  'formats','numbers','pictures','cubes','slicers','solvers','reviews','queries','query-exercises','query-files','nonlinear',
  'charts','calculated','models','dates','text','advanced','controls','drawings'];
function examples(){
  const output={};
  for(const key of [...suites,'functions','office','structure']){
    const bytes=fs.readFileSync(path.join(root,'results/'+key+'.json'));
    const report=JSON.parse(bytes);
    assert.equal(report.app,build.appSha256,key+' HTML');assert.equal(report.wasm,build.wasmSha256,key+' Wasm');
    const rows=report.results,stats={sha256:sha(bytes)};
    if(key==='structure'){
      assert.equal(report.dataset,baseline.dataset.sha256);
      assert.equal(report.complete,400);
      for(const {files,source,output,matched} of Object.values(report.counts)){
        int(files,400);int(source);int(output);int(matched,Math.min(source,output));
      }
      stats.features=Object.keys(report.counts).length;
    }else{
      assert(rows.length>0,key);
      stats.workbooks=rows.length;
      assert.equal(rows.length,new Set(rows.map(r=>r.name)).size);
      if(key==='numbers'){
        const {examples}=require('./number-examples.cjs');
        assert.deepEqual(rows.map(r=>[r.name,r.sha256,r.cases,r.numbers]),examples,key);
        for(const r of rows)assert.equal(r.displayed,r.numbers,r.name+' numeric display');
        stats.displays=sum(rows,'displayed');stats.numbers=sum(rows,'numbers');
      }
      const querySuite=key==='queries'||key==='query-exercises'||key==='query-files';
      if(querySuite){
        const {examples,inputHashes}=key==='queries'?require('./query-examples.cjs'):require('./'+key+'.cjs');
        if(inputHashes)for(const r of rows)assert.deepEqual(r.inputs,inputHashes(r.name));
        assert.deepEqual(rows.map(r=>[r.name,r.sha256,r.definitions,r.plans,r.tables,r.cases]),examples.map(r=>r.slice(0,6)),key);
      }
      for(const r of rows){
        assert.match(r.sha256??r.workbook??r.digest,digest);
        if(key==='office'){
          int(r.live);int(r.results);int(r.matched,r.results);assert.equal(r.stable,true);
        }else if(querySuite){
          int(r.matched,r.cases);assert.equal(r.stable,true);
          require('./query-examples.cjs').verifyPositions(r);
        }else if(key==='functions'){
          int(r.cases);int(r.cells);int(r.matched,r.cases);int(r.matchedCells,r.cells);
          assert.equal(r.live,r.cases);assert.equal(r.stable,r.cases);assert.equal(r.saved,r.formulas);
          int(r.prefixed);assert.equal(r.preserved,r.prefixed);
        }else{
          int(r.matched);assert.equal(r.stable,true);assert.equal(r.matched,r.cases??r.cells,key);
        }
      }
      stats.matched=sum(rows,'matched');
      stats.checked=rows.reduce((n,r)=>n+(key==='office'?r.results:r.cases??r.cells),0);
    }
    output[key]=stats;
  }
  return output;
}
function main(){
  const write=process.argv.includes('--write');
  const report=write?collect():JSON.parse(fs.readFileSync(output,'utf8'));
  assert.deepEqual(selected(report,Object.keys(build)),build,'Compatibility report uses a different app. See real/README.md.');
  assert.equal(report.dataset,baseline.dataset.sha256);
  assert.deepEqual(report.settings,{dateOrder:'MDY',language:'en'});
  const summary=summarize(report),fixtures=examples();
  if(write){
    const {cases,...metadata}=report;
    const text=JSON.stringify({...metadata,summary,fixtures},null,2).slice(0,-2)+',\n  "cases": [\n    '+
      cases.map(r=>JSON.stringify(r)).join(',\n    ')+'\n  ]\n}\n';
    fs.writeFileSync(output,text);
  }else{
    assert.deepEqual(summary,report.summary);
    assert.deepEqual(fixtures,report.fixtures);
  }
  console.log('Current offline HTML, Blood Wasm and '+Object.keys(fixtures).length+' compatibility reports verified.');
  console.log(summary.roundTrip,summary.screened,summary.recalculation);
}
if(require.main===module)main();
module.exports={summarize,examples,collect};
