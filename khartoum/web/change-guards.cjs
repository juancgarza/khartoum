'use strict';
const fs=require('node:fs'),{resolve}=require('node:path');
require('./harness.cjs')('Explain a change · cancellation, stale state, missing evidence, recipe replay and redacted file workers',
async({p,run,press,assert,menu,go})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  const reads=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))reads.push(r.url())});
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click({timeout:5000});
  const all=()=>run(()=>[serializeBook(),undo.length]);
  const close=async()=>{await press('Escape');await desk.waitFor({state:'hidden'})};
  await run(()=>loadBook(encoreWorkbook()));await go('Settlement!E5');
  const initial=await all();
  await run(()=>{
    const t=window.changeJobs={total:0,live:0,hold:0};
    window.Worker=class extends Worker{
      postMessage(data,...transfer){
        if(typeof data?.source!=='string'||!data.module)return super.postMessage(data,...transfer);
        this.counted=true;t.total++;t.live++;
        if(t.hold===t.total)t.resume=()=>super.postMessage(data,...transfer);
        else super.postMessage(data,...transfer);
      }
      terminate(){
        if(this.counted){this.counted=false;t.live--;delete t.resume}
        super.terminate();
      }
    };
  });
  const hold=async n=>run(n=>{
    const t=changeJobs;t.hold=t.total+n;t.owner=book;t.baseline=model;t.saved=values;
  },n);
  const waiting=async()=>{
    await p.waitForFunction(()=>!!changeJobs.resume);
    assert(await run(()=>changeJobs.live===1&&changeJobs.owner===book&&changeJobs.baseline===model&&changeJobs.saved===values));
  };
  const idle=async()=>{
    await p.waitForFunction(()=>changeJobs.live===0);
    assert.deepEqual(await all(),initial);
    assert.equal(await desk.locator('.ch-results').count(),0);
  };
  const permission=desk.getByRole('checkbox',{name:/Allow formula access/});
  const start=async()=>{
    await menu('Review','Explain a change…');await click('Use earlier Encore');
    await permission.check();await click('Explain change');
  };
  await hold(1);await start();await waiting();await click('Stop');await idle();
  await hold(5);await permission.check();await click('Explain change');await waiting();
  await close();await idle();
  await hold(4);await start();await waiting();await click('Inspect');await idle();await close();
  await hold(4);await start();await waiting();
  await run(()=>{change(()=>put(current(),7,15,'independent edit'));changeJobs.resume()});
  await desk.getByText(/workbook changed/i).waitFor();
  assert.equal(await desk.locator('.ch-results').count(),0);
  assert.equal(await run(()=>current().rows[15][7]),'independent edit');
  await close();await press('Control+z');await idle();
  const versions=await run(()=>{
    const baseline=encoreWorkbook(true),copy=encoreWorkbook(true),error=[];
    const compare=b=>agentSession({formulas:true},revisionWorkbook(b)).call('explain_change',
      {address:'Settlement!E5',includeValues:true});
    for(const edit of [
      file=>file.sheets[1].hiddenRows=[4],
      file=>file.sheets[1].styles.C6.numFmt=';;;',
      file=>file.sheets[0].rows[4][4]='=ROUND(A5-C5,2)+0',
      file=>file.sheets[1].rows[4][2]='=100'
    ]){
      const f=structuredClone(copy);edit(f);
      try{compare(f);error.push('leaked')}
      catch(e){error.push(e.message)}
    }
    const fresh=compare(baseline);
    return {error,last:fresh.difference};
  });
  assert.equal(versions.last,-120);
  assert.doesNotMatch(JSON.stringify(versions.error),/leaked|1200|Inputs|C6|A5|ROUND/);
  await idle();
  const example=name=>fs.readFileSync(resolve(__dirname,'../examples/'+name));
  const sample=name=>({name,buffer:example(name),mimeType:'application/octet-stream'});
  const choose=async(name,source)=>{
    const requested=p.waitForEvent('filechooser');await click(name);await (await requested).setFiles(source);
  };
  await menu('Review','Agent workbench…');await click('Recipes');
  await choose('Open recipe…',sample('Encore-Changes.khrecipe.json'));
  await btn('Choose baseline…').waitFor();
  await choose('Choose baseline…',sample('Encore-Earlier.xlsx'));
  await click('Run recipe');assert.match(await desk.locator('.problem').innerText(),/Allow formula access/);
  await desk.getByRole('checkbox',{name:/Allow formula comparisons/}).check();
  await click('Run recipe');await btn('Edit recipe').waitFor({timeout:30000});
  assert.match(await desk.innerText(),/3 changed inputs.*8 combinations matched.*1200.*1080.*-255\.5.*1350/s);
  await click('Edit recipe');await click('Check files…');
  await choose('Choose workbooks…',['Encore.xlsx','Encore-Reviewed.xlsx'].map(sample));
  await permission.check();await click('Run on files');await btn('Excel report').waitFor({timeout:45000});
  assert.match(await desk.innerText(),/2 of 2 files returned identical results twice/);
  assert.match(await desk.locator('.aw-file-detail').innerText(),/3 changed inputs.*8 combinations matched.*6 orders/);
  await close();await idle();
  const report=await run(async()=>{
    const file=(workbook)=>new File([serializeBook(workbook)],workbook.name+'.khartoum');
    const reference=await agentBaselineBytes(file(encoreWorkbook(true)));
    const job=changeRecipe('Settlement!E5'),files=[file(encoreWorkbook())];
    const run=allowed=>agentRunFiles(files,job,true,new AbortController().signal,()=>{},allowed,reference);
    const denied=await run(false),result=await run(true);
    const report=agentBatchWorkbook(result,false),rows=report.sheets.find(s=>s.name==='Changes').rows;
    return {denied:denied.totals.errors,redacted:JSON.stringify([report,agentBatchExport(result,false)]),row:rows[5]};
  });
  assert.equal(report.denied,1);
  assert.doesNotMatch(report.redacted,/Inputs!|Settlement|Encore|255\.5|1080|1200|1350/);
  assert.deepEqual(report.row,['1','1','3','8','6','Matched','unavailable','unavailable']);
  await idle();
  const evidence=await run(()=>{
    const compare=(prior,latest,format)=>{
      const version=row=>{
        const s=sheet('Counts',[row]);
        if(format)s.styles.A1={numFmt:format};
        return revisionWorkbook({name:'private file',index:0,sheets:[s]});
      };
      const reference=version(prior),later=version(latest);
      return withRevision(later,()=>{
        const result=agentSession({formulas:true},reference).call('explain_change',
          {address:'Counts!'+ref(latest.length-1,0),includeValues:true});
        const report=changeReport(result);
        const reopened=fromExcel(snapshotReportBytes(report),'anonymous',true);
        return {difference:result.difference,canRestore:result.canRestore,labels:report.sheets[0].rows[5].slice(1,3),
          serialized:JSON.stringify([result,report,reopened])};
      });
    };
    const f='=COUNTIF(A1:B1,C1)',row=a=>[a,'private red','private red',f];
    const date=n=>[String(n),'=A1-40000'];
    return [compare(row('private red'),row("'=NEVER(A9)")),compare(date(45658),date(45701),'yyyy-mm-dd'),
      compare(['','8','=SUM(A1:B1)'],['4','8','=SUM(A1:B1)'])];
  });
  assert.deepEqual(evidence.map(e=>[e.difference,e.canRestore,...e.labels]),[
    [-1,false,'Earlier text','Current text'],[43,false,'Earlier date','Current date'],[4,false,'Blank','4']]);
  assert.doesNotMatch(JSON.stringify(evidence),/private|NEVER|COUNTIF|45658|45701|40000/);
  await idle();assert.deepEqual(reads,[]);
},{offline:true});
