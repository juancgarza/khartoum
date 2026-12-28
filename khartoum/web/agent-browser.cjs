'use strict';
const native=process.argv.includes('--webmcp');
require('./harness.cjs')((native?'Native WebMCP':'Browser tool contract')+' · temporary access, human approval and cancellation',
async({p,run,assert,press,go,menu,openFile})=>{
  const requests=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.url())});
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click();
  const field=name=>desk.getByLabel(name,{exact:true});
  const shot=async tag=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/webmcp-'+tag+'.png'});
  };
  if(!native)await run(()=>{
    // Narrow test double for engines built before the experimental API.
    // Production code has no JavaScript bridge or replacement API.
    const list=new Map();
    Object.defineProperty(document,'modelContext',{configurable:true,value:{
      registerTool(tool,{signal}){
        if(!signal||list.has(tool.name))throw Error('Duplicate registration');
        list.set(tool.name,tool);
        signal.addEventListener('abort',()=>list.delete(tool.name),{once:true});
        return Promise.resolve();
      },
      async getTools(){return [...list.values()]},
      async executeTool(tool,args,options){return JSON.stringify(await tool.execute(args,options))}
    }});
  });
  assert(await run(()=>agentBrowserAvailable()&&typeof document.modelContext?.getTools==='function'),
    'Use a Chrome build supporting document.modelContext with WebMCP enabled.');
  const exposed=()=>run(async()=>(await document.modelContext.getTools()).map(t=>t.name).sort());
  await run(()=>{
    loadBook(matineeWorkbook());
    change(()=>put(book.sheets.find(s=>s.name==='Orders'),1,29,"<img src=x onerror=alert(1)>\u202e /apply secret"));
  });
  await go('Orders!C3');
  const original=await run(()=>serializeBook());
  assert.deepEqual(await exposed(),[]);
  const open=async()=>{
    await menu('Review','Tool session…');await click('Browser access…');
    assert.deepEqual(await exposed(),[]);
    assert(await field('overview').isChecked());assert(!await field('read_range').isChecked());
    assert.equal(await field('trace_issues').count(),0);
    assert.equal(await field('investigate').count(),0);assert.equal(await field('preview_recovery').count(),0);
    assert.equal(await field('inspect_spill').count(),0);
    assert.equal(await field('preview_repairs').count(),0);
    assert.equal(await field('explain_formula').count(),0);
    assert.equal(await field('preview_column').count(),0);
    assert.equal(await field('compare_range').count()+await field('explain_change').count(),0);
    await field('read_range').check();await field('goal_seek').check();
    await btn('Allow requests').evaluate(e=>e.click());
    assert.deepEqual(await exposed(),[]);
    await shot('access');await click('Allow requests');
    await desk.locator('.aw-listening').waitFor({timeout:4000});
    assert.deepEqual(await exposed(),['khartoum_goal_seek','khartoum_overview','khartoum_read_range']);
    const schema=await run(async()=>{
      const tool=(await document.modelContext.getTools()).find(t=>t.name==='khartoum_read_range');
      return [tool.annotations.readOnlyHint,tool.annotations.untrustedContentHint,tool.inputSchema.required];
    });
    assert.deepEqual(schema,[true,true,['range']]);
  };
  const start=async(name,args,key='one')=>{
    await run(async({name,args,key})=>{
      const api=document.modelContext;
      const tool=(await api.getTools()).find(t=>t.name==='khartoum_'+name);
      const cancel=new AbortController();
      window.testRequests??={};
      const request=window.testRequests[key]={cancel};
      request.promise=api.executeTool(tool,args,{signal:cancel.signal})
        .then(raw=>({value:JSON.parse(raw)}),e=>({error:String(e)}))
        .then(response=>request.answer=response);
    },{name,args,key});
  };
  const complete=async(key='one')=>{
    await p.waitForFunction(k=>window.testRequests[k]?.answer,key,{timeout:4000});
    return run(k=>window.testRequests[k].answer,key);
  };
  const blocked=async(key='one')=>{
    const response=await complete(key);
    assert(response.error,JSON.stringify(response));assert.doesNotMatch(response.error,/Matinee|Orders|2358|Gross|secret/);
  };
  const wait=()=>btn('Share this result').waitFor({timeout:4000});
  await open();
  await start('read_range',{range:'Matinee!E5'});await blocked();
  assert.equal(await btn('Share this result').count(),0);
  await start('overview',{});await wait();
  const payload=field('Result to share');
  const overview=JSON.parse(await payload.innerText());
  assert.deepEqual(overview.items.map(t=>t.sheet),['Orders']);
  await start('read_range',{range:'Orders!E3'},'other');await blocked('other');
  await btn('Share this result').evaluate(b=>b.click());
  assert(await run(()=>!testRequests.one.answer));await click('Decline');await blocked();
  assert.equal(await desk.locator('.aw-command-card').count(),0);
  await start('read_range',{range:'Orders!B30'});await wait();
  assert.match(await payload.innerText(),/\\u202e/);
  assert.equal(await desk.locator('.aw-command-pending img').count(),0);
  await run(()=>window.testRequests.one.cancel.abort());await blocked();
  await btn('Share this result').waitFor({state:'hidden',timeout:3000});
  await start('read_range',{range:'Orders!E3'});await wait();
  const preview=JSON.parse(await payload.innerText());
  assert.equal(preview.cells[0].value,48);assert(!Object.hasOwn(preview.cells[0],'source'));
  await shot('preview');await click('Share this result');
  assert.deepEqual((await complete()).value,preview);
  await start('goal_seek',{input:'Orders!C3',output:'Orders!E3',goal:120});await wait();
  await click('Share this result');assert.equal((await complete()).value.proposal.edits[0].to,5);
  await click('Replay');await desk.getByText(/Every field matched on replay/).waitFor();assert.match(await desk.innerText(),/Every field matched on replay · 2 results/);
  assert.equal(await run(()=>serializeBook()),original);
  await click('Review changes');assert.deepEqual(await exposed(),[]);
  await press('Escape');assert.equal(await run(()=>serializeBook()),original);

  await open();await start('overview',{});await wait();
  await click('End session');await blocked();assert.deepEqual(await exposed(),[]);
  await press('Escape');
  await open();await start('overview',{});await wait();
  await run(()=>change(()=>put(current(),0,30,'changed')));
  await click('Share this result');await blocked();assert.deepEqual(await exposed(),[]);
  await press('Escape');
  await open();await start('overview',{});await wait();
  await press('Escape');await blocked();assert.deepEqual(await exposed(),[]);
  await open();await start('read_range',{range:'Orders!E3'});await wait();
  await run(()=>current().hiddenRows=[2]);
  await click('Share this result');await blocked();assert.deepEqual(await exposed(),[]);
  await run(()=>delete current().hiddenRows);
  await press('Escape');
  await menu('Review','Tool session…');
  await field('Allow formula text, explanations and formula proposals').check();await click('Browser access…');
  assert(!await field('explain_formula').isChecked());
  await field('overview').uncheck();await field('explain_formula').check();await field('preview_column').check();await click('Allow requests');
  await desk.locator('.aw-listening').waitFor();
  assert.deepEqual(await exposed(),['khartoum_explain_formula','khartoum_preview_column']);
  await start('explain_formula',{address:'Orders!E3'});await wait();
  assert.match(await desk.innerText(),/Multiply \[@Seats\] by \[@Price\]/);
  assert(!await run(()=>window.testRequests.one.answer));
  await click('Share this result');
  const why=(await complete()).value;
  assert.equal(why.result.value,48);assert.equal(why.items.at(-1).operator,'*');
  await start('preview_column',{table:'BoxOffice',name:'House net',operation:'decrease_by',left:'Gross',value:0.2,digits:2});
  await wait();assert(!await run(()=>window.testRequests.one.answer));await click('Share this result');
  const proposal=(await complete()).value.proposal;
  assert.equal(proposal.formula,'=ROUND([@Gross]*(1-0.2),2)');assert.equal(proposal.rows,22);
  assert.equal(await run(()=>tableByName('BoxOffice').table.columns.length),6);
  await click('End session');await press('Escape');assert.deepEqual(await exposed(),[]);
  await menu('Review','Tool session…');await click('Browser access…');
  await field('overview').uncheck();await field('read_record').check();await field('check_record').check();
  await field('preview_record').check();await click('Allow requests');await desk.locator('.aw-listening').waitFor();
  assert.deepEqual(await exposed(),['khartoum_check_record','khartoum_preview_record','khartoum_read_record']);
  const key={table:'BoxOffice',keys:[{field:'Receipt',equals:'VS-1002'}]};
  await start('read_record',{...key,fields:['Gross']});await wait();await click('Share this result');
  const receipt=(await complete()).value;assert.equal(receipt.cells[0].value,48);assert(!receipt.cells[0].source);
  await start('check_record',{...key,checks:[{field:'Seats',expected:2}]});await wait();await click('Share this result');
  assert((await complete()).value.ok);
  await start('preview_record',{...key,input:'Seats',goal:120,output:'Gross'});await wait();
  assert(!await run(()=>window.testRequests.one.answer));await click('Share this result');
  assert.equal((await complete()).value.proposal.edits[0].to,5);
  await click('Replay');await desk.getByText(/Every field matched on replay/).waitFor();assert.match(await desk.innerText(),/Every field matched on replay · 3 results/);
  assert.equal(await run(()=>valueAt(2,2)),'2');await click('End session');await press('Escape');
  assert.deepEqual(await exposed(),[]);
  // A file attachment is private to one session. The selected sheets and
  // tools are checked again inside the worker for every traced request.
  const baseline=require('node:path').join(__dirname,'../examples/Encore-Earlier.xlsx');
  const formula=field('Allow formula text, explanations and formula proposals');
  await run(()=>loadBook(encoreWorkbook()));await go('Settlement!E5');
  const sourceBook=await run(()=>serializeBook());
  async function pairSetup(all){
    await menu('Review','Tool session…');
    if(all)await click('All visible');
    await desk.getByText('Compare with an earlier workbook',{exact:true}).click();
    await formula.check();await field('Baseline workbook').setInputFiles(baseline);
    assert(!await formula.isChecked());await formula.check();
    await click('Browser access…');await field('overview').uncheck();
    await field('compare_range').check();await field('explain_change').check();
    assert(!await field('preview_restore').isChecked());await field('preview_restore').check();
    assert.match(await desk.locator('.aw-browser-scope').innerText(),/Encore-Earlier.xlsx/);
    await click('Allow requests');await desk.locator('.aw-listening').waitFor({timeout:6000});
    assert.deepEqual(await exposed(),['khartoum_compare_range','khartoum_explain_change','khartoum_preview_restore']);
    const schema=await run(async()=>JSON.stringify(await document.modelContext.getTools()));
    assert.doesNotMatch(schema,/Encore|Settlement|Inputs!C|1080|1200/);
  }
  const range='Settlement!A5:E8',address='Settlement!E5';
  const longAnswer=async()=>{
    await p.waitForFunction(()=>window.testRequests.one?.answer,null,{timeout:45000});return complete();
  };
  await pairSetup(false);
  for(const [name,args] of [['preview_restore',{address}],['explain_change',{address,includeValues:true}],['compare_range',{range:'Inputs!C5:C7'}],
    ['compare_range',{range,baseline:'a.xlsx'}]]){
    await start(name,args);
    const report=await longAnswer();assert(report.error);assert.doesNotMatch(report.error,/Inputs|Encore|Settlement|ROUND|1080/);
    assert.equal(await btn('Share this result').count(),0);
  }
  await start('compare_range',{range});await wait();
  const cells=JSON.parse(await payload.innerText());
  assert.equal(cells.changed,6);assert.equal(cells.formulas,0);
  assert.doesNotMatch(JSON.stringify(cells),/Inputs|Encore|ROUND|1200|1080/);
  await click('Decline');await blocked();assert.equal(await desk.locator('.aw-command-card').count(),0);
  await click('End session');await press('Escape');assert.deepEqual(await exposed(),[]);
  await pairSetup(true);
  await start('compare_range',{range,show:'numeric',limit:3});await wait();
  const page=JSON.parse(await payload.innerText());
  assert.equal(page.items.at(-1).address,address);assert.equal(page.next,3);
  await click('Share this result');assert.deepEqual((await longAnswer()).value,page);
  await start('explain_change',{address:page.items.at(-1).address});
  await btn('Share this result').waitFor({timeout:45000});
  const reasons=JSON.parse(await payload.innerText());
  assert.equal(reasons.inputs,3);assert.equal(reasons.combinations,8);assert.equal(reasons.calculations,16);
  assert.doesNotMatch(JSON.stringify(reasons),/Encore|ROUND|Ticket|1080|1200|255\.5/);
  assert(!await run(()=>testRequests.one.answer));await shot('paired');
  await click('Share this result');assert.deepEqual((await longAnswer()).value,reasons);
  await start('preview_restore',{address,relation:'at_least',goal:1200});
  await btn('Share this result').waitFor({timeout:45000});
  const restoration=JSON.parse(await payload.innerText());
  assert.equal(restoration.search.result,1350);assert.equal(restoration.proposal.edits[0].to,15);
  assert.equal(restoration.checks.steps[0].args.checks.length,4);
  assert(!await run(()=>testRequests.one.answer));await shot('target');
  await click('Share this result');assert.deepEqual((await longAnswer()).value,restoration);
  assert.equal(await run(()=>serializeBook()),sourceBook);
  await click('Replay');await desk.getByText(/Every field matched on replay · 3 results/).waitFor({timeout:45000});
  const saving=p.waitForEvent('download');await click('Save recipe');
  const raw=require('node:fs').readFileSync(await (await saving).path(),'utf8');
  assert.deepEqual(JSON.parse(raw).steps.map(s=>s.tool),['compare_range','explain_change']);
  assert.doesNotMatch(raw,/\.xlsx|Earlier|Encore|Inputs|ROUND|1080|1200/);
  await start('explain_change',{address,includeValues:true});await btn('Share this result').waitFor({timeout:45000});
  assert.equal(JSON.parse(await payload.innerText()).difference,-120);
  await click('End session');await blocked();await press('Escape');
  assert.deepEqual(await exposed(),[]);assert.equal(await run(()=>serializeBook()),sourceBook);
  await run(()=>loadBook(intermissionWorkbook()));await go('Statement!E5');
  const intermission=await run(()=>serializeBook());
  await menu('Review','Tool session…');await click('All visible');await formula.check();
  await click('Browser access…');await field('overview').uncheck();await field('trace_issues').check();
  await click('Allow requests');await desk.locator('.aw-listening').waitFor({timeout:4000});
  assert.deepEqual(await exposed(),['khartoum_trace_issues']);
  await start('trace_issues',{includeInputs:true});await btn('Share this result').waitFor({timeout:20000});
  const diagnosis=JSON.parse(await payload.innerText());
  assert.deepEqual([diagnosis.issues,diagnosis.starts,diagnosis.groups],[13,4,2]);
  assert.deepEqual(diagnosis.inputs,[{address:'Shows!D4',starts:4}]);
  assert.doesNotMatch(JSON.stringify(diagnosis),/Intermission|4380|=ROUND|formula\b/);
  assert(!await run(()=>testRequests.one.answer));
  await click('Share this result');assert.deepEqual((await longAnswer()).value,diagnosis);
  await click('Replay');await desk.getByText(/Every field matched on replay/).waitFor();
  await click('End session');await press('Escape');
  assert.deepEqual(await exposed(),[]);assert.equal(await run(()=>serializeBook()),intermission);
  // A tool cannot gain the individual observations it needs. Restrict a
  // diagnostic run first and withhold a separately authorized preview.
  await menu('Review','Tool session…');await click('All visible');await formula.check();
  await click('Browser access…');await field('overview').uncheck();
  await field('investigate').check();await click('Allow requests');
  assert.deepEqual(await exposed(),[]);
  for(const tool of ['trace_issues','check_cells','preview_inputs','preview_recovery'])await field(tool).check();
  await click('Allow requests');await desk.locator('.aw-listening').waitFor({timeout:6000});
  await start('investigate',{address:'Statement!E5'});await btn('Share this result').waitFor({timeout:25000});
  const probe=JSON.parse(await payload.innerText());
  assert.equal(probe.lead,'input');assert.equal(probe.status,'limited');
  assert.deepEqual(probe.trail.map(t=>t.status),['read','read','permission','permission']);
  assert.doesNotMatch(JSON.stringify(probe),/4380|ROUND|Intermission/);
  assert(!await run(()=>testRequests.one.answer));await click('Share this result');
  assert.deepEqual((await longAnswer()).value,probe);
  await start('preview_recovery',{input:'Shows!D4',values:[17,18,19],checks:[{address:'Statement!E5',expected:4380}]});
  await btn('Share this result').waitFor({timeout:25000});
  const recovered=JSON.parse(await payload.innerText());
  assert.equal(recovered.search.matches,1);assert.equal(recovered.proposal.edits[0].to,18);
  assert(!await run(()=>testRequests.one.answer));await click('Decline');await blocked();
  await click('End session');await press('Escape');
  assert.deepEqual(await exposed(),[]);assert.equal(await run(()=>serializeBook()),intermission);
  await run(()=>loadBook(standbyWorkbook()));await go('Standby!A7');
  const originalList=await run(()=>serializeBook());
  await menu('Review','Tool session…');await formula.check();
  await click('Browser access…');await field('overview').uncheck();
  assert(!await field('inspect_spill').isChecked());
  await field('inspect_spill').check();await click('Allow requests');
  await desk.locator('.aw-listening').waitFor({timeout:4000});
  assert.deepEqual(await exposed(),['khartoum_inspect_spill']);
  await start('inspect_spill',{address:'Orders!H9'});await blocked();
  await start('inspect_spill',{address:'Standby!A7',move:'F7'});await blocked();
  await start('inspect_spill',{address:'Standby!A7',suggestSpace:true});await wait();
  const inspected=JSON.parse(await payload.innerText());
  assert.equal(inspected.space,'Standby!F7:I12');assert.equal(inspected.total,3);
  assert.doesNotMatch(JSON.stringify(inspected),/Orders|Already printed|=SORT|432|proposal/i);
  await btn('Share this result').evaluate(b=>b.click());
  assert(!await run(()=>testRequests.one.answer));
  await click('Share this result');assert.deepEqual((await complete()).value,inspected);
  await click('Replay');await desk.getByText(/Every field matched on replay/).waitFor();
  assert.equal(await btn('Review changes').count(),0);
  await click('End session');await press('Escape');
  assert.deepEqual(await exposed(),[]);assert.equal(await run(()=>serializeBook()),originalList);
  // Both sides of a WebMCP grant use the cancellable worker path. Test a
  // stopped calculation, a stopped recheck and an approved count-only answer.
  const bytes=require('node:fs').readFileSync(require('node:path').join(__dirname,'../examples/Marquee.xlsx'));
  await openFile('Marquee.xlsx',bytes);await p.waitForFunction(()=>book.name==='Marquee');
  const saved=await run(()=>serializeBook());
  const allowSources=async()=>{
    await menu('Review','Tool session…');
    await field('Allow previews using saved inputs inside this XLSX').check();
    await click('Browser access…');await field('overview').uncheck();
    assert(!await field('preview_links').isChecked());
    await field('preview_links').check();await click('Allow requests');
    await desk.locator('.aw-listening').waitFor({timeout:4000});
    assert.deepEqual(await exposed(),['khartoum_preview_links']);
  };
  await allowSources();
  await start('preview_links',{sheet:'Restricted'});await blocked();
  await start('preview_links',{savedLinks:true});await blocked();
  await run(()=>{
    const original=calculateInWorker;
    window.calculations={hold:true,count:0,waiting:false};
    calculateInWorker=async(source,now,signal,name)=>{
      if(!calculations.hold){calculations.count++;return original(source,now,signal,name)}
      calculations.waiting=true;
      try{
        await new Promise((_,reject)=>signal.addEventListener('abort',()=>reject(Error('private process')),{once:true}));
      }finally{calculations.waiting=false}
    };
  });
  const paused=()=>p.waitForFunction(()=>calculations.waiting);
  const stopped=async()=>{
    await blocked();await p.waitForFunction(()=>!calculations.waiting);
    assert.equal(await desk.locator('.aw-command-card').count(),0);
    assert.equal(await run(()=>serializeBook()),saved);
  };
  await start('preview_links',{});await paused();
  await start('preview_links',{},'other');await blocked('other');
  await click('Cancel calculation');await stopped();
  await run(()=>{calculations.hold=false});
  await start('preview_links',{});await wait();
  const first=JSON.parse(await payload.innerText());
  assert.equal(first.comparison.after,29);
  assert.doesNotMatch(JSON.stringify(first),/Counts|Settlement|Rates|Marquee|2924|\.xlsx|!E5|Saved source/i);
  await run(()=>{calculations.hold=true});await click('Share this result');await paused();
  await run(()=>testRequests.one.cancel.abort());await stopped();
  await run(()=>{calculations.hold=false});
  await start('preview_links',{});await wait();await click('Share this result');
  assert.deepEqual((await complete()).value,first);
  assert.equal(await run(()=>calculations.count),6);
  assert.equal(await desk.locator('.aw-command-card').count(),1);
  await click('Replay');await desk.getByText(/Every field matched on replay/).waitFor();
  assert.equal(await run(()=>serializeBook()),saved);
  await click('End session');await press('Escape');assert.deepEqual(await exposed(),[]);
  if(!native){
    // Registration can fail after other tools have already been added.
    await run(()=>{
      const api=document.modelContext,add=api.registerTool;
      api.registerTool=(tool,opts)=>tool.name.endsWith('read_range')?Promise.reject(Error('Registration failed')):add(tool,opts);
    });
    await menu('Review','Tool session…');await click('Browser access…');
    await field('read_range').check();await click('Allow requests');
    await desk.locator('.problem').filter({hasText:/Could not register/}).waitFor({timeout:3500});
    assert.deepEqual(await exposed(),[]);await press('Escape');
  }
  assert.deepEqual(requests,[]);
},{offline:true},native?{args:['--enable-blink-features=WebMCP']}:{});
