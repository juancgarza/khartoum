// One set of counts for the interactive report and the workbook. Do not
// embed raw test cases, workbook labels, file paths or response messages.
'use strict';
const assert=require('node:assert/strict'),path=require('node:path'),fs=require('node:fs');
const {execFileSync}=require('node:child_process');
const labels={
  grid:{'fast-formula-parser':'Fast Formula Parser',gnumeric:'Gnumeric',hyperformula:'HyperFormula',
    ironcalc:'IronCalc cases','ironcalc-unit':'IronCalc unit tests',libreoffice:'LibreOffice',poi:'Apache POI',univer:'Univer'},
  archive:{independent:'Neither',external:'External links',volatile:'Volatile calls',both:'Both'},
  changes:{input:'Inputs',answer:'Answers',edit:'Input to answer'},
  recovery:{all:'All copies',clean:'Matching originals',existing:'Other originals'},
  leads:{input:'Shared input for errors',saved_input:'Shared input for differences',spill:'Spill size or obstruction',
    loop:'Circular reference',links:'External links',errors:'Other errors',saved:'Other differences',none:'No lead'}
};
function count(n){
  assert(Number.isSafeInteger(n)&&n>=0,'Invalid report count');
  return n;
}
function fields(row,keys){
  return Object.fromEntries(keys.split(' ').map(k=>[k,count(row[k])]));
}
function rows(group,source,keys){
  return Object.entries(labels[group]).map(([key,label])=>({label,...fields(source[key],keys)}));
}
function grouped(group,source,total,keys){
  const items=rows(group,source,keys);
  const overall=fields(total,keys);
  for(const key of Object.keys(overall))assert.equal(items.reduce((n,v)=>n+v[key],0),overall[key],group+' '+key);
  return {items,total:overall};
}
// Registry coverage is independent of test coverage. The worksheet build
// checks these helper names against the actual picker before exporting.
const helperNames=new Set(('ARRAYFORMULA ARRAY_CONSTRAIN COUNTUNIQUE FLATTEN JOIN REGEXMATCH SPLIT '+
  'TO_TEXT ISBETWEEN SPARKLINE ADD MINUS MULTIPLY DIVIDE').split(' '));
const reasons={
  'wrong-value':'Different values','wrong-error':'Different error codes',
  'error-for-value':'Only Khartoum returned an error','value-for-error':'Only Excel returned an error',
  'wrong-spill-size':'Different spill size','wrong-spilled-value':'Different spilled values',
  'excel-dropped-formula':'Excel dropped the formula','excel-read-as-user-function':'Read as a user function',
  'excel-lacks-function':'Function unavailable in Excel','volatile':'Volatile calculation',
  'volatile-precedent':'Depends on a volatile cell','environment':'Environment dependent',
  'excel-unstable':'Unstable reference result','excel-abandoned-array':'Array abandoned by Excel'
};
function reasonsFor(bag){
  return Object.entries(bag).map(([key,n])=>{
    assert(Object.hasOwn(reasons,key));
    return [reasons[key],count(n)];
  });
}
function functionIndex(groups){
  const model=require('../../khartoum/web/model-node.cjs').loadModel();
  const native=model.supportedFunctions(model.engine);
  const byName=new Map(groups.map(row=>[row.name,row]));
  assert.equal(byName.size,groups.length);
  const remaining=['No function listed','Other names'];
  const tested=groups.map(row=>row.name).filter(name=>!remaining.includes(name));
  const names=Array.from(new Set([...native,...helperNames,...tested])).sort();
  const items=names.map(name=>{
    assert(/^[A-Z][A-Z0-9._]{0,39}$/.test(name),name);
    const entry=byName.get(name);
    const status=native.has(name)?(helperNames.has(name)?'Both':'Blood'):helperNames.has(name)?'Helper':'Unlisted';
    const counts=entry?fields(entry,'cases counted pass fail unsupported error skip multiple'):
      {cases:0,counted:0,pass:0,fail:0,unsupported:0,error:0,skip:0,multiple:0};
    return {name,status,...counts,log:entry?[...reasonsFor(entry.differences),...reasonsFor(entry.exclusions)]:[]};
  });
  const rest=remaining.filter(k=>byName.has(k)).map(k=>({name:k,...fields(byName.get(k),'cases counted pass skip multiple')}));
  return {items,rest};
}
function project({grid,corpus,changes,recovery}){
  const {appSha256,wasmSha256}=grid.build;
  for(const b of [corpus.build,changes.build,recovery.header]){
    assert.equal(b.appSha256,appSha256,'Mismatched app versions');
    assert.equal(b.wasmSha256,wasmSha256,'Mismatched engines');
  }
  assert.equal(changes.header.reader,recovery.header.reader,'Mismatched readers');
  for(const digest of [appSha256,wasmSha256,changes.header.reader])assert.match(digest,/^[a-f0-9]{64}$/);
  const last=Math.max(...[grid,corpus,changes,recovery].map(r=>Date.parse(r.createdAt)));
  const formulas=grouped('grid',grid.suites,grid.total,'files cases skip counted pass fail unsupported error');
  assert.equal(formulas.total.files,1783);
  formulas.index=functionIndex(grid.byFunction);
  for(const key of ['cases','counted','pass','skip']){
    const all=[...formulas.index.items,...formulas.index.rest];
    assert.equal(all.reduce((sum,r)=>sum+r[key],0),formulas.total[key],key);
  }
  formulas.differences=reasonsFor(grid.differences);
  formulas.exclusions=reasonsFor(grid.exclusions);
  for(const row of formulas.items){
    assert.equal(row.cases,row.skip+row.counted);
    assert.equal(row.counted,row.pass+row.fail+row.unsupported+row.error);
  }
  const b=corpus.baseline,{issues,dates,links}=corpus;
  const archive=grouped('archive',b.strata,b,'files checked exact matched withAnswers allMatched allExact untested');
  assert.equal(archive.total.files,5455);
  for(const row of archive.items){
    assert(row.exact<=row.matched&&row.matched<=row.checked-row.untested);
    assert(row.allExact<=row.allMatched&&row.allMatched<=row.withAnswers&&row.withAnswers<=row.files);
  }
  archive.open=fields(b,'load calculated reopened withWarnings failures');
  const compared=fields(links.matches,'files checked before after improved regressed changedMismatches savedErrorsToValues');
  archive.sources={...fields(links,'files withInputs withPreview gained equal fewer lost mixedGains fullyMatched'),matches:compared};
  assert.equal(archive.sources.files,b.strata.external.files+b.strata.both.files);
  assert(compared.files<=links.withPreview&&links.withPreview<=links.files&&links.withInputs<=links.files);
  assert.equal(links.gained+links.equal+links.fewer,compared.files);
  assert(links.mixedGains<=links.gained&&links.fewer+links.mixedGains<=links.lost);
  assert(links.lost<=links.fewer+links.mixedGains+links.equal&&links.lost<=compared.regressed);
  assert(links.fullyMatched<=compared.files-links.lost&&compared.regressed<=compared.changedMismatches);
  assert.equal(compared.after,compared.before+compared.improved-compared.regressed);
  assert(compared.regressed<=compared.before&&compared.improved<=compared.checked-compared.before);
  assert(compared.changedMismatches<=compared.checked-compared.after&&compared.savedErrorsToValues<=compared.changedMismatches);
  archive.spills=fields(b.spillEvidence,'files checked matched edge');
  archive.copies=fields(b.roundtrip,'files stable results same formulas retained');
  archive.excluded=fields(corpus.inventory,'missing volatile');
  const pairs=grouped('changes',changes.byKind,changes.all,'pairs verified changed both bothChanged revised');
  pairs.target=fields(changes.all.target,'attempted proposed single checks');
  assert.equal(pairs.total.pairs,1910);
  const iv=issues.investigation;
  const investigation={...fields(issues,'files unchanged failures'),...fields(iv,'steps unavailable noLeadComplete'),
    ...fields(iv.status,'complete limited blocked'),dates:fields(dates,'files suggested improved'),
    calendar:fields(dates.investigation,'tried suggested'),
    leads:Object.entries(labels.leads).map(([k,label])=>({label,books:count(iv.leads[k])}))};
  const a=investigation;
  assert.equal(a.complete+a.limited+a.blocked,a.unchanged);
  assert.equal(a.unchanged+a.failures,a.files);
  assert.equal(a.leads.reduce((n,v)=>n+v.books,0),a.complete+a.limited);
  const fixes=rows('recovery',recovery,'books first offered exact wrong silent silentExact checks control controlProposal');
  for(const key of Object.keys(fixes[0]))if(key!=='label')assert.equal(fixes[0][key],fixes[1][key]+fixes[2][key]);
  assert.equal(fixes[0].books,146);
  for(const r of fixes){
    assert(r.exact<=r.first&&r.first<=r.offered&&r.offered<=r.books);
    assert(r.exact+r.wrong<=r.books&&r.silentExact<=r.silent&&r.silent<=r.books&&r.controlProposal<=r.control);
  }
  return {appSha256,wasmSha256,asOf:new Date(last).toISOString().slice(0,10),formulas,archive,pairs,investigation,fixes};
}
function verified(){
  const reports={};
  for(const [name,script] of Object.entries({grid:'grid',corpus:'corpus',changes:'change',recovery:'recovery'})){
    execFileSync(process.execPath,[path.join(__dirname,script+'-score.mjs'),'--check'],{stdio:['ignore','ignore','inherit']});
    reports[name]=JSON.parse(fs.readFileSync(path.join(__dirname,'../results',name+'.json'),'utf8'));
  }
  return project(reports);
}
module.exports={project,verified,functionIndex};
