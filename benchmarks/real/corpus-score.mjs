// Recalculate the public totals from local, count-only JSONL files. The
// public receipt never includes file identities, text or cell locations.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {resolve,join} from 'node:path';
import recorded from './recorded.cjs';

const {installed,sha}=recorded;
const dir=fileURLToPath(new URL('.',import.meta.url));
const receipt=resolve(dir,'../results/corpus.json');
const indexDigest='2ba1727b56446feb258012fbca2a88d55e14fa3a0fd4d3157b7ea6afefbad439';
const revision='49b73a94775fb489063f60ca1865e3a650079a79';
const manifest='e4198c6e2629e4924260eb925408f7d5109a927a';
const now=46383.25;
const sum=(rows,get)=>rows.reduce((n,r)=>n+get(r),0);
const digest=path=>sha(readFileSync(path));
const tools=()=>({adapter:digest(join(dir,'corpus.mjs')),prepare:digest(join(dir,'corpus.py')),
  browserAdapter:digest(join(dir,'grid-engine.mjs'))});
const integer=n=>{
  assert(Number.isSafeInteger(n)&&n>=0,'Expected a nonnegative count');
  return n;
};
const total=(rows,key)=>sum(rows,r=>integer(typeof r[key]==='boolean'?Number(r[key]):r[key]??0));
const totals=(rows,fields)=>Object.fromEntries(fields.split(' ').map(k=>[k,total(rows,k)]));
const count=(rows,predicate)=>rows.filter(predicate).length;
const sumColumns=(rows,fields)=>({files:rows.length,...totals(rows,fields)});
const buckets=['independent','external','volatile','both'];
const category=s=>buckets[Number(s.externalBooks>0)+2*Number(s.volatile>0)];
const referenceFields='withAnswers allMatched allExact checked matched exact unavailable untested savedErrors sameErrors newErrors errorsToValues';
const reasons=['pending','empty','visibility','unstable','no_gain','regression','tie','suggested'];
const blocks=['calculation','grouped','structure','visibility','unstable','capacity','other'];
const language=/^(?:MDY|DMY) \/ (?:en|es|fr|de|it|pt|ko|ja|zh|sv)$/;
function validateScores(r){
  for(const k of referenceFields.split(' '))integer(r[k]);
  assert(r.exact<=r.matched&&r.matched+r.unavailable+r.untested<=r.checked);
  assert(r.sameErrors<=r.exact&&r.sameErrors+r.errorsToValues<=r.savedErrors);
  assert(r.newErrors+r.savedErrors+r.untested<=r.checked);
  assert(r.matched+r.errorsToValues+r.newErrors+r.unavailable+r.untested<=r.checked);
}
function scores(records){
  // A workbook that could not recalculate contributes no matches. Its
  // answers still count in the denominator. Empty reference sets stay out
  // of the all-matched workbook numerator and denominator.
  return sumColumns(records.map(({source:s,result:r})=>{
    if(!r.failure)assert.equal(r.checked,s.references);
    const result={checked:integer(s.references),untested:s.references-integer(r.checked??0),
      ...totals([r],'matched exact unavailable savedErrors sameErrors newErrors errorsToValues'),
      withAnswers:Number(s.references>0),allMatched:Number(s.references>0&&r.matched===s.references),
      allExact:Number(s.references>0&&r.exact===s.references)};
    validateScores(result);
    return result;
  }),referenceFields);
}
function spillEvidence(rows){
  const summary={files:0,checked:0,matched:0,edge:0};
  for(const r of rows){
    const checked=integer(r.richSpills??0),matched=integer(r.richMatches??0),edge=integer(r.richEdges??0);
    assert(edge<=matched&&matched<=checked);
    if(!r.failure){
      const saved=integer(r.savedErrors??0);
      assert(checked<=saved&&matched<=saved-integer(r.sameErrors??0));
    }
    if(checked)summary.files++;
    summary.checked+=checked;summary.matched+=matched;summary.edge+=edge;
  }
  return summary;
}
function baseline(records){
  const rows=records.map(r=>r.result);
  const copies=rows.filter(r=>r.reopened);
  for(const r of rows){
    if(!r.failure)assert(r.reopened&&r.saved&&r.calculated&&r.load);
    if(r.reopened){
      const d=r.roundtrip;
      assert(integer(d.retained)<=r.formulas&&integer(d.changed)<=d.retained&&integer(d.same)<=d.results);
      assert(integer(d.exact)<=d.same);
    }
  }
  const stable=r=>{
    const t=r.roundtrip;
    return t.results===t.same&&!t.added&&!t.tabs&&!t.shapes&&r.formulas===t.retained&&!t.changed&&!t.newFormulas;
  };
  return {
    ...scores(records),...Object.fromEntries(['load','calculated','saved','reopened'].map(key=>[key,count(rows,r=>r[key])])),
    failures:count(rows,r=>r.failure),withWarnings:count(rows,r=>r.warnings>0),
    strata:Object.fromEntries(buckets.map(group=>[group,scores(records.filter(r=>category(r.source)===group))])),
    common:scores(records.filter(r=>r.source.upstream)),
    spillEvidence:spillEvidence(rows),
    roundtrip:{files:copies.length,stable:count(copies,stable),formulas:total(copies,'formulas'),
      strict:count(copies,r=>stable(r)&&r.roundtrip.exact===r.roundtrip.results),
      ...totals(copies.map(r=>r.roundtrip),'retained changed newFormulas results same exact added shapes tabs')}
  };
}
function reviews(records){
  const rows=records.map(r=>r.result);
  for(const r of rows)assert(r.failure?!r.review:r.review?.unchanged===true,'A review changed the input');
  const all=rows.filter(r=>r.review).map(r=>r.review);
  const eligible=all.filter(d=>!d.blocked);
  const blockedBy={};
  for(const r of all)if(r.blocked){
    assert(blocks.includes(r.blocked));
    blockedBy[r.blocked]=(blockedBy[r.blocked]||0)+1;
  }
  return {eligible,summary:{files:records.length,failures:count(rows,r=>r.failure),
    unchanged:all.length,blocked:all.length-eligible.length,blockedBy}};
}
function links(records){
  const {eligible,summary}=reviews(records);
  const linked=eligible.filter(r=>r.linked>0),preview=linked.filter(r=>r.rewritten>0);
  const comparable=preview.map(r=>r.comparison).filter(c=>c?.checked>0);
  for(const d of linked){
    assert(integer(d.rewritten)<=d.linked&&integer(d.unresolved)<=d.linked);
    assert(d.rewritten+d.unresolved>=d.linked);
    if(!d.rewritten)continue;
    assert(d.values>0&&d.sources>0&&d.effects);
    assert(d.effects.downstream<=d.effects.changed&&d.effects.clearedErrors+d.effects.newErrors<=d.effects.changed);
    const c=d.comparison;
    if(!c)continue;
    for(const field of ['checked','before','after','improved','regressed','changedMismatches','savedErrorsToValues'])integer(c[field]);
    assert.equal(c.after,c.before+c.improved-c.regressed);
    assert(c.before<=c.checked&&c.improved<=c.checked-c.before&&c.regressed<=c.changedMismatches);
    assert(c.after<=c.checked&&c.before<=c.checked&&c.improved<=c.after&&c.regressed<=c.before);
    assert(c.savedErrorsToValues<=c.changedMismatches&&c.changedMismatches<=c.checked-c.after);
  }
  return {...summary,withInputs:count(records,r=>r.source.externalValues>0),
    inventoried:count(records,r=>r.result.review?.linked!=null),
    withVisibleLinks:count(records,r=>r.result.review?.linked>0),withPreview:preview.length,
    gained:count(comparable,c=>c.after>c.before),equal:count(comparable,c=>c.after===c.before),
    fewer:count(comparable,c=>c.after<c.before),lost:count(comparable,c=>c.regressed>0),
    mixedGains:count(comparable,c=>c.after>c.before&&c.regressed>0),
    fullyMatched:count(comparable,c=>c.after===c.checked),
    unresolvedWorkbooks:count(linked,r=>r.unresolved>0),
    unknownCoverage:count(preview,r=>r.unrecorded===null),
    withMissingEntries:count(preview,r=>r.unrecorded>0),withRefreshErrors:count(preview,r=>r.refreshErrors>0),
    ...totals(linked,'linked excluded sources unavailable values rewritten unresolved missingPoints'),
    effects:totals(preview.map(r=>r.effects),'changed downstream clearedErrors newErrors'),
    matches:sumColumns(comparable,'checked before after improved regressed changedMismatches savedErrorsToValues')};
}
const investigationLeads=['none','errors','saved','input','saved_input','loop','spill','links','dates'];
const investigationActions=['errors','error_path','spill','links','excel','differences','saved_path','dates'];
const investigationStatuses=['complete','limited','blocked'];
function verifyInvestigations(data,files,dateTrial=false){
  const {status,leads,actions,steps,unavailable}=data;
  for(const [labels,counts] of [[investigationStatuses,status],[investigationLeads,leads],[investigationActions,actions]]){
    assert.deepEqual(Object.keys(counts).sort(),[...labels].sort());
    for(const label of labels)integer(counts[label]);
  }
  const calls=files-status.blocked;
  assert.equal(calls,status.complete+status.limited);
  assert.equal(sum(Object.values(leads),integer),calls);
  assert.equal(sum(Object.values(actions),integer),integer(steps));
  assert.equal(actions.errors,calls);
  assert.equal(actions.links,calls);
  assert(steps<=8*calls&&integer(unavailable)<=8*status.limited);
  assert(actions.excel<=calls&&actions.differences<=actions.excel&&actions.saved_path<=actions.differences);
  assert(actions.error_path<=calls&&actions.spill<=calls&&actions.dates<=actions.differences);
  assert(leads.dates<=actions.dates&&leads.spill<=actions.spill&&leads.saved_input<=actions.saved_path);
  assert(leads.input<=actions.error_path&&leads.saved<=actions.differences);
  assert(integer(data.noLeadComplete)<=leads.none&&data.noLeadComplete<=status.complete);
  if(dateTrial)assert(integer(data.tried)<=actions.dates&&leads.dates<=integer(data.suggested)&&data.suggested<=data.tried);
  else assert.equal(actions.dates,0);
  return data;
}
function investigations(records,dateTrial=false){
  const counts=labels=>Object.fromEntries(labels.map(k=>[k,0]));
  const data={status:counts(investigationStatuses),leads:counts(investigationLeads),
    actions:counts(investigationActions),steps:0,unavailable:0,noLeadComplete:0,
    ...(dateTrial?{tried:0,suggested:0}:{})};
  for(const r of records){
    const {status,actions,lead,unavailable,tried}=r.investigation;
    assert(investigationStatuses.includes(status)&&investigationLeads.includes(lead));
    assert(Array.isArray(actions)&&new Set(actions).size===actions.length);
    assert(integer(unavailable)<=actions.length&&(!unavailable||status==='limited'));
    data.status[status]++;
    if(status==='blocked'){assert(!actions.length&&!tried&&lead==='none');continue}
    data.leads[lead]++;
    if(lead==='none'&&status==='complete')data.noLeadComplete++;
    assert(actions[0]==='errors'&&actions.includes('links'));
    const follows=(next,prior)=>!actions.includes(next)||
      (actions.includes(prior)&&actions.indexOf(next)>actions.indexOf(prior));
    assert(follows('error_path','errors')&&follows('differences','excel')&&
      follows('saved_path','differences')&&follows('dates','differences'));
    for(const name of actions){
      assert(investigationActions.includes(name));
      data.actions[name]++;
    }
    data.steps+=actions.length;data.unavailable+=unavailable;
    assert(!actions.includes('dates')||dateTrial);
    assert(!tried||tried===true&&actions.includes('dates'));
    assert(lead!=='dates'||tried&&r.suggestion);
    if(tried){data.tried++;if(r.suggestion)data.suggested++}
  }
  return verifyInvestigations(data,records.length,dateTrial);
}

function dates(records){
  const {eligible,summary}=reviews(records),accepted=eligible.filter(r=>r.suggestion);
  const outcomes={};
  const choices={};
  for(const r of eligible){
    assert(reasons.includes(r.reason));
    outcomes[r.reason]=(outcomes[r.reason]||0)+1;
    assert.equal(Boolean(r.suggestion),r.reason==='suggested');
    if(!r.suggestion)continue;
    const s=r.suggestion;
    assert.equal(s.checked,r.checked);
    assert.equal(s.matched,r.matched+integer(s.improved));
    assert.equal(s.regressed,0);
    assert(s.matched<=r.checked&&s.matched>r.matched);
    const setting=s.dateOrder+' / '+s.calendar;
    assert(language.test(setting));
    choices[setting]=(choices[setting]||0)+1;
  }
  return {...summary,...totals(eligible,'checked matched'),reasons:outcomes,choices,investigation:investigations(eligible,true),suggested:accepted.length,
    improved:sum(accepted,r=>r.suggestion.improved),fullyMatched:count(accepted,r=>r.suggestion.matched===r.checked)};
}

// Current errors and changed Excel caches can overlap. Store two separate
// denominators. Include refused files and suppressed cells in each one.
const traceFields='checked issues groups starts cycles shared links leads routes hops clipped members';
const refusals=['unstable','capacity','other'];
function traceFacts(row,basis){
  for(const key of traceFields.split(' '))integer(row[key]);
  const {checked,issues,groups,starts,cycles,shared,links,leads,routes,hops,clipped,members}=row;
  assert(groups<=starts&&starts+shared<=issues&&issues<=checked&&cycles<=issues);
  assert(issues-starts<=links&&clipped<=routes&&hops<=routes*7);
  assert(basis==='errors'||leads===0);
  if(!issues)assert(!links&&!routes&&!leads&&!members);
}
function traceTotals(records,basis){
  const rows=records.map(r=>r[basis]);
  for(const f of rows){
    if(basis==='saved'&&f.status==='empty')continue;
    integer(f.target);
    if(f.status==='checked'){
      traceFacts(f,basis);
      assert(typeof f.partial==='boolean'&&f.issues<=f.target&&(f.partial||f.issues===f.target));
      if(f.issues){
        assert(f.groups&&f.members&&f.members<=8&&f.leads<=8&&f.routes>=2+f.members&&f.routes<=24);
        assert(f.leads===0||f.starts>=2);
      }
    }else assert(refusals.includes(f.status));
  }
  const tested=rows.filter(r=>r.status==='checked');
  return {empty:count(rows,r=>r.status==='empty'),tested:tested.length,target:total(rows,'target'),
    affected:count(tested,r=>r.issues>0),partial:count(tested,r=>r.partial),withLeads:count(tested,r=>r.leads>0),
    withLinks:count(tested,r=>r.links>0),grouped:count(tested,r=>r.groups<r.issues),
    refused:Object.fromEntries(refusals.map(reason=>[reason,count(rows,r=>r.status===reason)])),
    ...totals(tested,traceFields)};
}
function verifyIssues(report){
  const {files,failures,unchanged}=report;
  assert.equal(integer(files),integer(failures)+integer(unchanged));
  verifyInvestigations(report.investigation,unchanged);
  for(const basis of ['errors','saved']){
    const r=report[basis];
    traceFacts(r,basis);
    const refused=sum(refusals,k=>integer(r.refused[k]));
    assert.equal(unchanged,integer(r.empty)+integer(r.tested)+refused);
    if(basis==='errors')assert.equal(r.empty,0);
    assert(integer(r.affected)<=r.tested&&r.affected<=r.groups&&integer(r.partial)<=r.tested);
    assert(integer(r.grouped)<=r.affected&&r.grouped<=r.issues-r.groups);
    assert(integer(r.withLinks)<=r.affected&&r.withLinks<=r.links);
    assert(integer(r.withLeads)<=r.affected&&r.withLeads<=r.leads&&r.leads<=8*r.withLeads);
    assert(r.issues<=integer(r.target)&&(r.partial||refused||r.issues===r.target));
    assert(r.affected<=r.members&&r.members<=8*r.affected);
    assert(r.routes>=2*r.affected+r.members&&r.routes<=24*r.affected);
  }
  return report;
}
function issues(records){
  const {eligible,summary}=reviews(records);
  assert.equal(summary.blocked,0);
  const {files,failures,unchanged}=summary;
  return verifyIssues({files,failures,unchanged,investigation:investigations(eligible),
    errors:traceTotals(eligible,'errors'),saved:traceTotals(eligible,'saved')});
}

function verify(r,build){
  assert.deepEqual(r.build,build,'The corpus report must use the installed app.');
  assert.deepEqual(r.tools,tools(),'Regenerate the workbook report with the current adapters.');
  assert.equal(r.archive,revision);
  assert.equal(r.manifest,manifest);
  assert.equal(r.indexSha256,indexDigest);
  assert.equal(r.clock,now);
  assert.equal(r.locale,'en-US');
  assert.equal(r.timeZone,'UTC');
  assert.match(r.chromium,/^\d+(\.\d+)+$/);
  for(const name of ['replay','links','dates','issues'])assert.match(r.receipts[name],/^[0-9a-f]{64}$/);
  const all=r.inventory;
  assert.deepEqual(all,{files:5455,macro:6,hashMatch:5452,upstream:5423,tabs:7850,stored:16978902,
    references:1155446,missing:69572,volatile:39351,externalBooks:502,externalValues:542809,refreshErrors:4615});
  const a=r.baseline,t=a.roundtrip,groups=buckets.map(key=>a.strata[key]);
  const spill=a.spillEvidence;
  assert.equal(spill.files,3);assert.equal(spill.checked,63);
  assert(integer(spill.edge)<=integer(spill.matched)&&spill.matched<=spill.checked);
  assert(spill.matched<=a.savedErrors-a.sameErrors);
  assert.equal(a.files,all.files);
  assert.equal(a.checked,all.references);
  assert.equal(a.common.files,all.upstream);
  assert.deepEqual(totals(groups,'files '+referenceFields),totals([a],'files '+referenceFields));
  for(const row of [a,...groups,a.common]){
    integer(row.files);validateScores(row);
    assert(row.allExact<=row.allMatched&&row.allMatched<=row.withAnswers&&row.withAnswers<=row.files);
  }
  assert(a.files>=a.load&&a.load>=a.calculated&&a.calculated>=a.saved&&a.saved>=a.reopened);
  assert.equal(a.files-a.reopened,a.failures);
  assert.equal(t.files,a.reopened);
  assert(t.strict<=t.stable&&t.stable<=t.files&&t.exact<=t.same&&t.same<=t.results&&t.retained<=t.formulas&&t.changed<=t.retained);
  assert.equal(verifyIssues(r.issues).files,all.files);
  const {links:l,dates:d}=r;
  for(const x of [l,d]){
    assert.equal(x.files,x.failures+x.unchanged);
    assert(x.blocked<=x.unchanged);
    assert(Object.keys(x.blockedBy).every(k=>blocks.includes(k)));
    assert.equal(sum(Object.values(x.blockedBy),integer),x.blocked);
  }
  assert.equal(l.files,268);assert.equal(l.files,a.strata.both.files+a.strata.external.files);
  assert.equal(l.withInputs,116);
  assert(l.withPreview<=l.withVisibleLinks&&l.withVisibleLinks<=l.inventoried&&l.inventoried<=l.files);
  assert.equal(integer(l.gained)+integer(l.equal)+integer(l.fewer),l.matches.files);
  assert(integer(l.mixedGains)<=l.gained&&l.fewer+l.mixedGains<=integer(l.lost));
  assert(l.lost<=l.fewer+l.mixedGains+l.equal&&l.lost<=l.matches.regressed);
  assert(integer(l.fullyMatched)<=l.matches.files-l.lost&&l.matches.files<=l.withPreview);
  assert.equal(l.matches.after,l.matches.before+l.matches.improved-l.matches.regressed);
  assert(l.matches.after<=l.matches.checked&&l.matches.savedErrorsToValues<=l.matches.changedMismatches);
  assert(l.matches.improved<=l.matches.checked-l.matches.before&&l.matches.regressed<=l.matches.before);
  assert(l.matches.regressed<=l.matches.changedMismatches);
  assert(l.matches.changedMismatches<=l.matches.checked-l.matches.after);
  assert(d.files<=a.strata.independent.withAnswers-a.strata.independent.allMatched);
  assert(Object.keys(d.reasons).every(k=>reasons.includes(k))&&Object.keys(d.choices).every(k=>language.test(k)));
  assert.equal(sum(Object.values(d.reasons),integer),d.unchanged-d.blocked);
  assert.equal(sum(Object.values(d.choices),integer),d.suggested);
  assert.equal(d.reasons.suggested||0,d.suggested);
  assert(verifyInvestigations(d.investigation,d.unchanged-d.blocked,true).suggested<=d.suggested);
  assert(d.fullyMatched<=d.suggested&&d.matched+d.improved<=d.checked);
  return r;
}
function compile(root,build){
  const index=join(root,'index.json');
  assert.equal(digest(index),indexDigest,'Run the pinned corpus.py preparation step.');
  const raw=JSON.parse(readFileSync(index,'utf8'));
  assert.equal(raw.source,revision);assert.equal(raw.list,manifest);
  const {files}=raw;
  const result={createdAt:new Date().toISOString(),archive:revision,manifest,indexSha256:indexDigest,
    sources:raw.pins,build,clock:now,locale:'en-US',timeZone:'UTC',tools:tools(),receipts:{},
    inventory:sumColumns(files,'macro hashMatch upstream tabs stored references missing volatile externalBooks externalValues refreshErrors')};
  function load(mode,subset){
    const path=join(root,mode+'.jsonl');
    const input=readFileSync(path,'utf8');
    const [head,...rows]=input.trim().split('\n').map(line=>JSON.parse(line));
    result.receipts[mode]=sha(input);
    result.chromium??=head.chromium;
    assert.deepEqual(head,{app:build.appSha256,...result.tools,index:indexDigest,mode,
      diagnostics:false,loadOnly:false,now,timeoutMs:mode==='replay'?120000:180000,chromium:result.chromium,
      ...(mode==='dates'?{baseline:result.receipts.replay}:{})},'Inconsistent '+mode+' inputs');
    assert.equal(rows.length,subset.length,'Incomplete '+mode+' run');
    return rows.map((r,i)=>{
      assert.equal(r.key,subset[i].key,'Missing, duplicate or out-of-order file in '+mode);
      return {source:subset[i],result:r};
    });
  }
  const records=load('replay',files);
  result.baseline=baseline(records);
  result.links=links(load('links',files.filter(s=>s.externalBooks)));
  const dateFiles=records.filter(({source:s,result:r})=>category(s)==='independent'&&r.calculated&&r.checked>r.matched);
  result.issues=issues(load('issues',files));
  result.dates=dates(load('dates',dateFiles.map(r=>r.source)));
  return verify(result,build);
}
if(process.argv[1]&&import.meta.url===pathToFileURL(resolve(process.argv[1])).href){
  const [, ,flag,...rest]=process.argv;
  assert(['--check','--write'].includes(flag)&&!rest.length,'Use --check or --write');
  const build=installed();
  const root=resolve(process.env.KH_CORPUS||join(dir,'../.out/corpus'));
  const r=flag==='--write'?compile(root,build):verify(JSON.parse(readFileSync(receipt,'utf8')),build);
  if(flag==='--write')writeFileSync(receipt,JSON.stringify(r,null,2)+'\n');
  const t=r.baseline;
  console.log('SpreadsheetBench archive',t.files,'files,',t.matched+'/'+t.checked,'cached formula values,',
    t.roundtrip.stable,'stable round trips,',r.links.withPreview,'link previews,',r.dates.suggested,'date suggestions,',
    r.issues.errors.issues,'current errors traced,',r.issues.saved.issues,'saved differences traced.');
}
export {baseline,links,dates,issues,verifyIssues,compile,verify,indexDigest};
