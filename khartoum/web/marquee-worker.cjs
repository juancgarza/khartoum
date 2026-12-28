'use strict';
const fs=require('node:fs'),{join}=require('node:path');
require('./harness.cjs')('Saved inputs · cancellation, stale proposals and the exact recalculation before commit',
async({p,run,assert,openFile,press})=>{
  const requests=[];
  p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.url())});
  await openFile('Marquee.xlsx',fs.readFileSync(join(__dirname,'../examples/Marquee.xlsx')));
  await p.waitForFunction(()=>book.name==='Marquee');
  const desk=p.locator('.agent-workbench[open]');
  const btn=name=>desk.getByRole('button',{name,exact:true}),click=name=>btn(name).click({timeout:8000});
  const accept=desk.getByRole('checkbox',{name:/Copy these saved inputs/});
  const apply='Reconnect 9 formulas',preview='Preview saved inputs';
  const show=async()=>{await p.click('#agent');await click('Review saved sources')};
  const close=async()=>{await press('Escape');await desk.waitFor({state:'detached'})};
  const state=()=>run(()=>[serializeBook(),undo.length]);
  const initial=await state();
  // Delay only calculation requests. Let the real Blob workers and Wasm
  // handle every completed pass, including a deliberately different one.
  await run(()=>{
    const t=window.jobs={live:0,total:0,hold:false,change:false,release:null};
    window.Worker=class extends Worker{
      postMessage(data,...transfer){
        if(typeof data?.source!=='string'||!data.module)return super.postMessage(data,...transfer);
        this.counted=true;t.live++;t.total++;
        if(t.change)data={...data,source:data.source+'\n100000\t123'};
        if(t.hold)t.release=()=>super.postMessage(data,...transfer);
        else super.postMessage(data,...transfer);
      }
      terminate(){
        if(this.counted){this.counted=false;t.live--;t.release=null}
        super.terminate();
      }
    };
  });
  const delay=()=>run(()=>{jobs.hold=true;jobs.original=book;jobs.baseline=model;jobs.cache=values});
  const waiting=async()=>{
    await p.waitForFunction(()=>!!jobs.release);
    assert(await run(()=>jobs.live===1&&jobs.original===book&&jobs.baseline===model&&jobs.cache===values));
  };
  const idle=async()=>{
    await p.waitForFunction(()=>jobs.live===0);
    assert.deepEqual(await state(),initial);
  };
  await show();await delay();await click(preview);await waiting();
  assert(await btn(preview).isDisabled());
  await click('Cancel preview');
  await desk.getByText('Preview stopped.',{exact:false}).waitFor();
  await idle();
  await click(preview);await waiting();
  await close();await idle();
  await show();await click(preview);await waiting();
  await click('Back');await idle();
  await click('Review saved sources');
  await run(()=>{jobs.hold=false});
  await click(preview);await accept.check();
  await delay();await click(apply);await waiting();
  await click('Cancel recalculation');
  await btn(apply).waitFor();await idle();
  assert(!await accept.isChecked());
  assert(await btn(apply).isDisabled());

  await accept.check();await click(apply);await waiting();
  await run(()=>{change(()=>put(current(),10,22,'independent edit'));jobs.hold=false;jobs.release()});
  await desk.getByText(/workbook changed/i).waitFor();
  assert.deepEqual(await run(()=>[book.sheets.length,undo.length,current().rows[22][10]]),[1,initial[1]+1,'independent edit']);
  await close();await press('Control+z');await idle();

  await show();await click(preview);await accept.check();
  await run(()=>{jobs.change=true});
  await click(apply);await desk.getByText(/recalculation differed/i).waitFor();await idle();
  await close();
  const trial=await run(async()=>{
    jobs.change=false;
    // Add a real filter outside the linked cells. Both control and proposal
    // need a second calculation with excluded rows available to SUBTOTAL.
    change(()=>{
      const s=current();
      for(const [i,v] of ['Zone','A','B'].entries())put(s,10,21+i,v);
      put(s,11,21,'=SUBTOTAL(3,K23:K24)');
      s.autoFilter=[10,21,10,23];s.filters=[{x:10,include:['A']}];
    });
    const baseline=serializeBook(),expected=reviewAgentLinks({});
    const start=jobs.total,signal=new AbortController().signal;
    const review=await previewAgentLinks({},signal,()=>{},()=>{});
    const ok=sameAgentData(expected.report,review.report)&&sameAgentResults(expected.test,review.test);
    const before=[ok,serializeBook()===baseline,jobs.total-start,valueAt(11,21)];
    await reconnectAgentLinks(review,{sources:true},signal,()=>{});
    return [before,jobs.total-start,book.sheets.length,valueAt(4,4),valueAt(11,21),jobs.live];
  });
  assert.deepEqual(trial,[[true,true,4,'1'],6,3,'2924','1',0]);
  await press('Control+z');await press('Control+z');await idle();
  // A stale second request, an extra pass, or a clock change must always
  // roll back. No usable reply can cross workbook or invocation boundaries.
  const denied=await run(async()=>{
    const results=[];
    for(const reason of ['source','clock','extra']){
      const review=reviewAgentLinks({}),passes=[];
      const rebuilt=finishWorkbookSteps(rebuildLinkSteps(review));
      await agentWorkerModel(review,rebuilt.copy,new AbortController().signal,()=>{},passes);
      if(reason==='source')passes[0].source+='\n';
      if(reason==='clock')passes[0].now++;
      if(reason==='extra')passes.push(passes[0]);
      try{applyReviewedLinks(review,{sources:true},rebuilt,passes);results.push(false)}
      catch(e){results.push(/changed/.test(e.message))}
    }
    return results;
  });
  assert.deepEqual(denied,[true,true,true]);await idle();
  assert.deepEqual(requests,[]);
});
