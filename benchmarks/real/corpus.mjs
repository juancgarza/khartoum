// Exercise the released OOXML reader, Blood evaluator and writer offline.
// The external reference set is read separately by corpus.py. Only counts,
// file hashes, coordinates and recognized function/error classes leave the
// browser. Never put private text, formula strings or raw errors in a log.
import {readFileSync,writeFileSync,appendFileSync,existsSync} from 'node:fs';
import {fileURLToPath} from 'node:url';
import {createHash} from 'node:crypto';
import {execFileSync} from 'node:child_process';
import {join,resolve} from 'node:path';
import assert from 'node:assert/strict';
import {startBrowser} from './grid-engine.mjs';
const here=fileURLToPath(new URL('.',import.meta.url));
const root=resolve(process.env.KH_CORPUS||join(here,'../.out/corpus'));
const sha=body=>createHash('sha256').update(body).digest('hex');
const digest=path=>sha(readFileSync(path));
const app=resolve(process.env.KH_TEST_HTML||join(here,'../../khartoum/Khartoum.html'));
const index=JSON.parse(readFileSync(join(root,'index.json'),'utf8'));
const now=46383.25;

function replay({encoded,reference,now,diagnostics,loadOnly,mode}){
  const original=book,active=model,cache=values;
  const data={load:false,calculated:false,saved:false,reopened:false,checked:0,matched:0,exact:0,unavailable:0,
    savedErrors:0,sameErrors:0,newErrors:0,errorsToValues:0};
  // Record strict equality separately from the worksheet's floating-point
  // tolerance. A different decimal spelling of the same double is equal.
  const exact=(kind,text,cell)=>cell?.type===kind&&(kind===1?Number(text)===Number(cell.text):text===cell.text);
  const bump=(counts,type)=>counts[type]=(counts[type]||0)+1;
  function open(bytes){
    const next=validateWorkbook(decodeBook(fromExcel(bytes,'Book',mode!=='replay')));
    delete next.pendingResults;
    for(const s of next.sheets)delete s.iterationSeeds;
    book=next;values=[];
    return next;
  }
  const type=v=>v?.type===1?'number':v?.type===2?'text':v?.type===4?'logical':v?.type===16?
    Object.hasOwn(errorsByValue,v.text)?v.text:'error':'blank';
  function compare(ref){
    const result={reasons:{},functions:{},types:{},sample:[]};
    let formulas=0;
    for(const source of model.inputs)for(const text of source.values())if(text.startsWith('='))formulas++;
    data.formulas=formulas;
    if(!ref)return;
    const names=new Map(book.sheets.map((s,i)=>[s.name,i]));
    const ids=ref.names.map(name=>names.get(name));
    const spills=new Set(ref.spillRecords);
    for(const [tab,k,kind,text] of ref.cells){
      const i=ids[tab],raw=model.inputs[i]?.get(k),live=raw?.startsWith('=');
      const cell=model.results[i]?.cells.get(k);
      data.checked++;
      if(kind===16){
        data.savedErrors++;
        // The raw comparison below still uses the scalar XML cache.
        if(spills.has(tab+':'+k)&&live&&cell?.type===16&&cell.text==='#SPILL!'){
          data.richMatches=(data.richMatches||0)+1;
          const [w,h]=cell.blocked||[0,0];
          if(k%maxCols+w>maxCols||Math.floor(k/maxCols)+h>maxRows)data.richEdges=(data.richEdges||0)+1;
        }
        if(live&&cell&&cell.type!==16)data.errorsToValues++;
      }else if(live&&cell?.type===16)data.newErrors++;
      if(live&&exact(kind,text,cell)){
        data.exact++;
        if(kind===16)data.sameErrors++;
      }
      if(live&&sameExcelResult(kind,text,cell)){data.matched++;continue}
      if(!live)data.unavailable++;
      if(!diagnostics)continue;
      const reason=live?resultChangeKind(kind,text,cell):'No formula';
      const name=raw?.match(/^=(?:_xlfn\.)?(?:_xlws\.)?([a-z][a-z0-9._]*)\s*\(/i)?.[1].toUpperCase();
      const fn=!name?'expression':bloodFunctions.has(name)?name:'unrecognized';
      const category=type({type:kind,text})+' to '+type(cell);
      bump(result.reasons,reason);bump(result.functions,fn);bump(result.types,category);
      if(result.sample.length<24)result.sample.push([tab,k,fn,reason,category]);
    }
    if(diagnostics&&data.matched<data.checked)data.differences=result;
  }
  // Count outputs from the first fresh calculation, before writing. Track
  // losses, extra cells and changed array extents in both directions.
  function compareReopen(first,copy,before,after){
    const counts={results:0,same:0,exact:0,added:0,shapes:0,tabs:0,retained:0,changed:0,newFormulas:0};
    const sample=[];
    for(const [i,s] of first.sheets.entries()){
      if(copy.sheets[i]?.name!==s.name)counts.tabs++;
      const inputs=before.inputs[i],next=after.inputs[i],a=before.results[i].cells,b=after.results[i]?.cells;
      for(const [k,text] of inputs){
        if(!text.startsWith('='))continue;
        const other=next?.get(k);
        if(other?.startsWith('=')){
          counts.retained++;
          if(text!==other)counts.changed++;
        }else if(diagnostics&&sample.length<16)sample.push([i,k,'lost']);
      }
      for(const [k,text] of next||[])if(text.startsWith('=')&&!inputs.get(k)?.startsWith('='))counts.newFormulas++;
      const extent=v=>v?.array?.DynamicAnchor||v?.array?.ArrayAnchor||null;
      for(const [k,value] of a){
        const other=b?.get(k);
        counts.results++;
        if(exact(value.type,value.text,other))counts.exact++;
        if(sameExcelResult(value.type,value.text,other))counts.same++;
        else if(diagnostics&&sample.length<16)sample.push([i,k,type(value)+' to '+type(other)]);
        if(String(extent(value))!==String(extent(other)))counts.shapes++;
      }
      for(const k of b?.keys()||[])if(!a.has(k))counts.added++;
    }
    counts.tabs+=Math.max(0,copy.sheets.length-first.sheets.length);
    data.roundtrip=counts;
    if(sample.length)data.examples=sample;
  }
  // Saved-source experiments and locale trials have their own input sets,
  // permissions and receipts. Neither can affect the baseline scores.
  // Check the visible population with two existing tools. Recalculate
  // every nonempty trace with observation enabled. Check the returned
  // addresses and each displayed hop directly against the live cells and
  // the recorded rectangles, independently of the graph builder.
  // Re-run the public investigator as a separate session. It receives
  // neither the reference answers nor the decisions of the direct checks.
  // No cell strings, addresses, keys or suggestions leave this function.
  function investigate(direct,testDates=false){
    const tools=['investigate','trace_issues','inspect_spill','check_links','check_excel'];
    const check=ok=>{if(!ok)throw Error('Investigation evidence mismatch')};
    let run;
    try{run=agentSession({tools,formulas:true},null,true).call('investigate',{testDates})}
    catch(error){
      if(!(error instanceof WorkbookToolError))throw error;
      return {status:'blocked',lead:'none',actions:[],unavailable:0};
    }
    const {status,lead,trail}=run;
    const actions=trail.map(t=>t.action),unavailable=trail.filter(t=>t.status!=='read').length;
    const saw=name=>actions.includes(name);
    const read=name=>trail.find(t=>t.action===name)?.result;
    check(run.steps===trail.length&&run.budget===8&&actions[0]==='errors');
    check(run.steps<=8&&new Set(actions).size===actions.length);
    check(['complete','limited'].includes(status)&&(!unavailable||status==='limited'));
    check(trail.every(s=>tools.includes(s.tool)&&['read','unavailable'].includes(s.status)));
    const errors=read('errors'),changes=read('differences'),spill=read('spill');
    const excel=read('excel'),dates=read('dates');
    check(saw('links')&&saw('excel')===run.original);
    check(saw('differences')===!!(excel&&excel.matched<excel.checked));
    for(const [basis,trace,path] of [['errors',errors,'error_path'],['saved',changes,'saved_path']]){
      check(saw(path)===!!trace?.issues);
      if(!trace)continue;
      if(!testDates){
        const answer=direct[basis];
        check(answer.status==='checked');
        for(const key of ['issues','checked','partial','starts','groups','cycles','shared'])check(trace[key]===answer[key]);
      }
      if(trace.partial)check(status==='limited');
      if(read(path)){
        const result=read(path);
        check(result.address===trace.sample[0].path.at(-1));
        check(result.paths.length&&result.paths.every(p=>p.path.at(-1)===result.address));
      }
    }
    if(testDates){
      if(excel&&direct.checked!=null)check(excel.checked===direct.checked&&excel.matched===direct.matched);
      if(dates)check(dates.trials===20&&dates.reason===direct.reason&&
        JSON.stringify(dates.suggestion)===JSON.stringify(direct.suggestion));
    }else{
      check(!saw('dates'));
      if(excel)check(excel.checked-excel.matched===direct.saved.target);
    }
    const leads={spill:['edge','blocked','capacity'].includes(spill?.state),loop:errors?.cycles||changes?.cycles,
      input:errors?.inputs?.length,dates:dates?.suggestion,saved_input:changes?.inputs?.length,
      links:read('links')?.total,errors:errors?.issues,saved:excel&&excel.matched<excel.checked};
    check(lead==='none'?!Object.values(leads).some(Boolean):Object.hasOwn(leads,lead)&&leads[lead]);
    return {status,lead,actions,unavailable,...(dates?{tried:true}:{})};
  }
  function reviewIssues(first,before,snapshot){
    const grant={tools:['check_excel','error_cells','trace_issues'],formulas:true};
    // The original never changes in this test. Compare the same session
    // path as the file reader to independent uncached calls on a copy.
    const scope=agentScope(grant),session=agentSession(grant,null,true);
    const saved=importBaselines.get(importChecks.get(book)),result={};
    let control;
    function verify(ok){if(!ok)throw Error('Trace evidence mismatch')}
    function tracedCopy(){
      if(!control){
        const next=configuredModel();
        next.captureReads=true;
        next.calculate(now);
        verify(sameAgentResults(before,next));
        control=next;
      }
      return control;
    }
    function inspect(basis){
      if(basis==='saved'&&!saved)return {status:'empty'};
      const isError=basis==='errors',params={basis,limit:8,...(isError?{includeInputs:true}:{})};
      const baseline=isError?session.call('error_cells',{limit:1}):session.call('check_excel',{limit:1});
      const target=isError?baseline.total:baseline.checked-baseline.matched;
      let r;
      try{r=session.call('trace_issues',params)}
      catch(error){
        if(!(error instanceof WorkbookToolError))throw error;
        const status=/changed during|pending formula/.test(error.message)?'unstable':
          /incomplete|smaller|reduce|at most/.test(error.message)?'capacity':'other';
        return {target,status};
      }
      const {checked,issues,groups,starts,cycles,shared,links,partial}=r;
      verify(issues<=target&&issues<=checked&&(partial||issues===target));
      if(!isError)verify(checked-issues===baseline.matched);
      const facts={status:'checked',target,checked,issues,groups,starts,cycles,shared,links,partial,
        leads:r.inputs?.length||0,routes:0,hops:0,clipped:0,members:0};
      verify(r.total===groups&&r.items.length===Math.min(groups,8));
      if(!issues){verify(!groups&&!starts&&!cycles&&!shared&&!links&&!facts.leads);return facts}
      const trial=tracedCopy(),reads=trial.observedReads;
      verify(reads);
      function replayTrace(args){
        const answer=session.call('trace_issues',args);
        const copy=withAgentWorkbook(first,trial,()=>agentSession(grant).call('trace_issues',args));
        verify(JSON.stringify(answer)===JSON.stringify(copy));
        return answer;
      }
      verify(JSON.stringify(r)===JSON.stringify(withAgentWorkbook(first,trial,()=>agentSession(grant).call('trace_issues',params))));
      const differences=new Set();
      if(!isError){
        const names=new Map(first.sheets.map((s,i)=>[s.name,i]));
        for(const [name,key,type,text] of saved){
          const i=names.get(name);
          if(!sameExcelResult(type,text,before.results[i].cells.get(key)))differences.add(i*tabStride+key);
        }
      }
      function issue(address){
        const {i,id}=scope.point(address);
        verify(isError?before.results[i].cells.get(id%tabStride)?.type===16:differences.has(id));
        return id;
      }
      function consumed(input,consumer){
        const i=Math.floor(consumer/tabStride),cell=before.results[i].cells.get(consumer%tabStride);
        const owner=cell?.array?.ArrayChild||cell?.array?.DynamicChild;
        const anchor=owner?i*tabStride+(owner[0]-1)*maxCols+owner[1]-1:consumer;
        if(anchor!==consumer&&anchor===input)return true;
        const pairs=reads.get(anchor)||[];
        for(let j=0;j<pairs.length;j+=2){
          const l=pairs[j],h=pairs[j+1];
          if(input>=l&&input<=h&&input%maxCols>=l%maxCols&&input%maxCols<=h%maxCols&&scope.visibleRange(l,h))return true;
        }
        return false;
      }
      function path(row){
        const ids=row.path.map(issue);
        verify(ids.length===Math.min(row.hops+1,8)&&!!row.clipped===(row.hops>=8));
        verify(new Set(ids).size===ids.length);
        facts.routes++;if(row.clipped)facts.clipped++;
        for(let j=1;j<ids.length;j++){
          if(j===4&&row.clipped)continue;
          verify(consumed(ids[j-1],ids[j]));facts.hops++;
        }
      }
      let n=0,s=0,m=0;
      for(const row of r.items){
        issue(row.address);path(row);
        verify(row.starts>0&&row.count>=row.starts+row.shared);
        n+=row.count;s+=row.starts;m+=row.shared;
      }
      verify(n<=issues&&s<=starts&&m<=shared);
      if(r.next===null)verify(n===issues&&s===starts&&m===shared);
      const lead=r.items[0],address=lead.path.at(-1);
      const group=replayTrace({basis,start:lead.address,limit:8});
      verify(group.total===lead.count&&group.start.address===lead.address);
      verify(new Set(group.items.map(item=>item.address)).size===group.items.length);
      for(const row of group.items){verify(row.path.at(-1)===row.address);path(row)}
      facts.members=group.items.length;
      const routes=replayTrace({basis,address,limit:8});
      verify(routes.target.address===address&&routes.total>=1&&routes.total<=starts);
      if(routes.next===null)verify(routes.items.some(item=>item.group===lead.address&&item.hops===lead.hops));
      for(const row of routes.items){
        verify(row.address===row.path[0]&&address===row.path.at(-1));path(row);
      }
      return facts;
    }
    result.errors=inspect('errors');
    result.saved=inspect('saved');
    result.investigation=investigate(result);
    verify(book===first&&model===before&&serializeBook()===snapshot);
    return {...result,unchanged:true};
  }
  function review(first,before){
    checkImportedResults();
    const snapshot=serializeBook();
    if(mode==='issues')return reviewIssues(first,before,snapshot);
    const changed=()=>book!==first||model!==before||serializeBook()!==snapshot;
    const links=mode==='links';
    const s=agentSession(links?{tools:['check_links','preview_links'],savedLinks:true}:{tools:['check_excel']});
    let result;
    try{
      if(links){
        const inventory=s.call('check_links');
        result={linked:inventory.total,files:inventory.files,tables:inventory.tables};
        if(inventory.total){
          const p=s.call('preview_links');
          if(p.linked!==inventory.total)throw Error('inventory');
          const {excluded,sources,unavailable,values,refreshErrors,missingPoints,unrecorded,
            rewritten,unresolved,comparison,effects}=p;
          Object.assign(result,{excluded,sources,unavailable,values,refreshErrors,missingPoints,
            unrecorded,rewritten,unresolved,comparison,effects});
          if(s.call('check_links').total!==inventory.total)throw Error('inventory');
        }
      }else{
        if(!importBaselines.has(importChecks.get(book)))result={reason:'empty'};
        else{
          const {checked,matched,dateReview}=s.call('check_excel',{suggestDates:true,limit:1});
          const {reason,suggestion}=dateReview;
          result={checked,matched,reason,suggestion};
        }
      }
    }catch(error){
      if(!(error instanceof WorkbookToolError))throw error;
      // Only export a fixed category. Do not include parser messages, workbook
      // identifiers, user data or any other part of the original exception.
      const blocked=model.calculationMode!=='auto'||model.pendingCalculation?.size?'calculation':
        groupedSheets().length?'grouped':book.structure?.lockStructure?'structure':
        /row visibility/.test(error.message)?'visibility':/control calculation/.test(error.message)?'unstable':
        /at most|fewer external|no room/.test(error.message)?'capacity':'other';
      result={...result,blocked};
    }
    if(!links&&!result.blocked)result.investigation=investigate(result,true);
    if(changed())throw Error('review changed workbook');
    return {...result,unchanged:true};
  }
  let stage='load';
  try{
    const first=open(fromBase64(encoded));
    data.load=true;
    data.warnings=book.importWarnings?.length||0;
    stage='calculate';
    const before=model=freshModel(null,now);
    data.calculated=true;
    if(mode!=='replay'){
      stage='review';
      data.review=review(first,before);
      return data;
    }
    stage='compare';
    compare(reference);
    if(!loadOnly){
      stage='write';
      const bytes=excelBytes(false);
      data.saved=true;
      stage='reopen';
      const second=open(bytes);
      stage='recalculate';
      const after=model=freshModel(null,now);
      stage='roundtrip';
      compareReopen(first,second,before,after);
      data.reopened=true;
    }
  }catch(error){
    data.failure=stage;
    if(diagnostics){
      const message=String(error.message);
      const categories=[
        ['size',/exceed|too large|limit|out of memory|too many/i],
        ['depth',/maxim.*stack|recurs/i],['wasm',/unreachable|bounds/i],
        ['style',/format|style|color|border|font/i],['range',/range|address|reference/i],
        ['chart',/chart|drawing/i],['table',/table/i],['date',/calendar|date|time/i],
        ['sheet',/worksheet|sheet/i],['name',/name/i],['xml',/xml/i]
      ];
      data.class=categories.find(([,re])=>re.test(message))?.[0]||'other';
      const frames=String(error.stack||'').split('\n').slice(1).map(x=>/^\s+at (?:Object\.)?([a-zA-Z_]\w*) \(/.exec(x)?.[1]);
      data.frames=frames.filter(k=>k&&typeof globalThis[k]==='function').slice(0,4);
    }
  }finally{book=original;model=active;values=cache}
  return data;
}

const flags=new Set(process.argv.slice(2));
for(const arg of flags)assert(['--diagnostic','--resume','--load-only','--links','--dates','--issues'].includes(arg),'Unknown flag');
const reviews=['links','dates','issues'].filter(mode=>flags.has('--'+mode));
assert(reviews.length<=1,'Choose a single review.');
const mode=reviews[0]||'replay';
const timeoutMs=mode==='replay'?120000:180000;
const diagnostics=flags.has('--diagnostic'),loadOnly=flags.has('--load-only');
const {KH_CORPUS_LIMIT:limit,KH_CORPUS_KEYS:keys,KH_CORPUS_RUN:label}=process.env;
assert(diagnostics||!limit&&!keys&&!loadOnly,'Samples are for diagnostics only');
if(label)assert(diagnostics&&/^[a-z][a-z0-9_-]+$/i.test(label));
const path=join(root,(label||(diagnostics?'diagnostic-'+mode:mode))+'.jsonl');
const fingerprint={app:digest(app),adapter:digest(fileURLToPath(import.meta.url)),prepare:digest(join(here,'corpus.py')),
  index:digest(join(root,'index.json')),browserAdapter:digest(join(here,'grid-engine.mjs')),mode,diagnostics,loadOnly,now,timeoutMs};
const wanted=keys?new Set(readFileSync(keys,'utf8').trim().split(/\s+/)):null;
const spillRecords=mode==='replay'?JSON.parse(execFileSync('python3',['-B',join(here,'corpus.py'),'--spill-records'],
  {encoding:'utf8',env:{...process.env,KH_CORPUS:root}})):{};
let candidates=index.files;
if(mode==='links')candidates=candidates.filter(f=>f.externalBooks>0);
if(mode==='dates'&&!diagnostics){
  // Test every nonvolatile workbook without an externalBook part that
  // recalculated at least one different value in this exact baseline.
  const baseline=join(root,'replay.jsonl');
  const [head,...rows]=readFileSync(baseline,'utf8').trim().split('\n').map(v=>JSON.parse(v));
  const {chromium,...base}=head;
  assert.deepEqual(base,{...fingerprint,mode:'replay',timeoutMs:120000});
  fingerprint.chromium=chromium;
  fingerprint.baseline=digest(baseline);
  assert.equal(rows.length,index.files.length);
  candidates=candidates.filter((f,i)=>{
    const r=rows[i];
    assert.equal(r.key,f.key);
    return !f.externalBooks&&!f.volatile&&r.calculated&&r.checked>r.matched;
  });
}
const input=candidates.filter(f=>!wanted||wanted.has(f.key)).slice(0,limit?+limit:undefined);
if(diagnostics)fingerprint.selection=sha(JSON.stringify(input.map(f=>f.key)));
if(wanted)assert.equal(input.length,wanted.size);
const complete=new Set();
let main,uses=0;
async function close(){
  const b=main;
  main=null;uses=0;
  if(b)await b.browser.close().catch(()=>{});
}
async function open(){
  if(uses>=100)await close();
  if(!main){
    main=await startBrowser();
    assert.equal(digest(app),fingerprint.app,'Application changed during replay');
    fingerprint.chromium??=main.browser.version();
    assert.equal(main.browser.version(),fingerprint.chromium);
  }
  uses++;return main;
}
async function run(source){
  const file=join(root,'files',source.key);
  const bin=readFileSync(file+'.bin');
  assert.equal(sha(bin),source.key);
  const json=readFileSync(file+'.json');
  assert.equal(sha(json),source.answers);
  const reference=mode==='replay'?JSON.parse(json):null;
  if(reference){
    assert.equal(reference.cells.length,source.references);
    reference.spillRecords=spillRecords[source.key];
  }
  const payload={encoded:bin.toString('base64'),reference,now,diagnostics,loadOnly,mode};
  const {page,errors}=await open();
  let timer;
  try{
    const timeout=new Promise((_,reject)=>{timer=setTimeout(()=>reject(Error('timeout')),timeoutMs)});
    const data=await Promise.race([page.evaluate(replay,payload),timeout]);
    if(errors.length)throw Error('offline');
    return data;
  }catch(error){
    await close();
    return {failure:error.message==='timeout'?'timeout':error.message==='offline'?'offline':'runtime'};
  }finally{clearTimeout(timer)}
}
const start=Date.now();
try{
  await open();
  if(flags.has('--resume')&&existsSync(path)){
    const [header,...records]=readFileSync(path,'utf8').trim().split('\n').map(v=>JSON.parse(v));
    assert.deepEqual(fingerprint,header);
    for(const [i,r] of records.entries()){
      assert.equal(input[i]?.key,r.key,'Unexpected order in partial receipt');
      complete.add(r.key);
    }
  }else{
    writeFileSync(path,JSON.stringify(fingerprint)+'\n',{flag:'wx'});
  }
  const stats={files:0,matched:0,checked:0,stable:0,results:0,failures:0};
  for(const source of input){
    const {key}=source;
    if(complete.has(key))continue;
    const data=await run(source);
    if(spillRecords[key])data.richSpills=spillRecords[key].length;
    appendFileSync(path,JSON.stringify({key,...data})+'\n');
    stats.files++;stats.failures+=Number(!!data.failure);
    if(mode==='replay'){stats.matched+=data.matched||0;stats.checked+=source.references||0}
    else if(mode==='issues'){
      for(const key of ['errors','saved']){
        stats.checked+=data.review?.[key]?.target||0;
        stats.matched+=data.review?.[key]?.issues||0;
      }
    }else{
      stats.matched+=data.review?.comparison?.after??data.review?.suggestion?.matched??data.review?.matched??0;
      stats.checked+=data.review?.comparison?.checked??data.review?.checked??0;
    }
    stats.stable+=data.roundtrip?.same||0;stats.results+=data.roundtrip?.results||0;
    if(stats.files%(mode==='replay'?100:20)===0||data.failure)console.log(Math.ceil((Date.now()-start)/1000)+'s',stats.files,
      stats.matched+'/'+stats.checked,mode==='issues'?'traced':'saved',stats.stable+'/'+stats.results,'returned',stats.failures,'errors',data.failure||'');
  }
  assert.equal(digest(app),fingerprint.app,'Application changed during replay');
  console.log(complete.size?'Completed remaining files':'Completed',stats);
}finally{await close()}
