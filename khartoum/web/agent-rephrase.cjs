'use strict';
const native=process.argv.includes('--native');
require('./harness.cjs')((native?'Native model availability':'Browser model contract')+' · opt-in rephrasing, literal checks and revocation',
async({p,run,assert,go,press})=>{
  const requests=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.url())});
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click({timeout:4500}),query=desk.getByLabel('Ask Khartoum',{exact:true});
  const host=desk.locator('.aq-suggestion'),status=text=>host.getByText(text).waitFor({timeout:4500});
  const q='Could you break Gross down by Section?';
  await run(()=>loadBook(matineeWorkbook()));await go('Orders!E3');
  const original=await run(()=>serializeBook());
  if(!native)await run(()=>{
    const spy=window.rewriteTest={creates:0,done:0,checks:0,requests:[],grants:[],ready:'downloadable',pending:false,reply:'{"question":"Gross by Section"}'};
    Object.defineProperty(window,'LanguageModel',{configurable:true,value:{
      async availability(config){spy.checks++;spy.config=config;return spy.ready},
      async create({initialPrompts,signal,...config}){
        if(JSON.stringify(spy.config)!==JSON.stringify(config))throw Error('Configuration changed');
        spy.creates++;spy.grants.push(initialPrompts);
        return {
          async prompt(text,options){
            spy.requests.push({text,schema:options.responseConstraint});
            if(options.signal!==signal)throw Error('Missing signal');
            if(spy.pending)await new Promise((resolve,reject)=>{
              signal.addEventListener('abort',()=>{spy.aborted=true;reject(new Error('Aborted'))},{once:true});
              spy.resume=resolve;
            });
            return spy.reply;
          },
          destroy(){spy.done++}
        };
      }
    }});
  });
  await run(()=>agentWorkbench('questions'));
  await query.fill(q);await click('Rephrase…');
  if(native){
    const v=await run(async()=>window.LanguageModel.availability({expectedInputs:[{type:'text',languages:['en']}],expectedOutputs:[{type:'text',languages:['en']}]}));
    console.log('Chrome '+p.context().browser().version()+' · built-in model status '+v);
    if(v!=='available'){
      await click('Rephrase on this device');await status(/No on-device model/);
      assert.equal(await query.inputValue(),q);await click('Cancel');
    }else await click('Cancel');
    await query.fill('Gross by Section');await click('Ask');assert.match(await desk.innerText(),/Stalls · \$1,050/);
    assert.deepEqual(requests,[]);return;
  }
  assert.equal(await run(()=>rewriteTest.checks),0);
  await btn('Rephrase on this device').evaluate(el=>el.click());assert.equal(await run(()=>rewriteTest.checks),0);
  await click('Rephrase on this device');await status(/No on-device model/);await click('Cancel');
  assert.equal(await run(()=>rewriteTest.creates),0);
  assert.deepEqual(await run(()=>rewriteTest.config.expectedInputs[0].languages),['en']);
  await query.fill('¿Qué Section sumó más Gross?');await click('Rephrase…');
  assert.equal(await desk.getByLabel('Question language',{exact:true}).inputValue(),'es');
  await click('Rephrase on this device');await status(/No on-device model/);
  assert.deepEqual(await run(()=>rewriteTest.config.expectedInputs[0].languages),['es']);
  await click('Cancel');
  await run(()=>rewriteTest.ready='available');
  await query.fill('What is Gross for Receipt VS-1002?');await click('Ask');
  const ask=async question=>{
    await query.fill(question);await click('Rephrase…');await click('Rephrase on this device');
  };
  await ask(q);await btn('Use suggestion').waitFor({timeout:4000});
  const inference=await run(()=>({requests:rewriteTest.requests,grants:rewriteTest.grants,done:rewriteTest.done}));
  assert.equal(inference.done,1);assert.equal(inference.requests.length,1);
  assert.deepEqual(JSON.parse(inference.requests[0].text),{question:q});
  assert(!inference.requests[0].schema.additionalProperties);
  assert.doesNotMatch(JSON.stringify(inference),/BoxOffice|VS-1002|Orders|Receipt|\$48|Stalls|Matinee/);
  assert.equal(await query.inputValue(),q);assert.match(await desk.locator('.aq-lead').innerText(),/\$48/);
  assert.match(await host.innerText(),/Gross by Section.*summarize/s);
  if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/ask-rewrite.png'});
  await click('Use suggestion');assert.equal(await query.inputValue(),'Gross by Section');
  assert.match(await desk.locator('.aq-lead').innerText(),/\$48/);await click('Ask');
  assert.match(await desk.locator('.aq-lead').innerText(),/Stalls · \$1,050/);
  for(const [text,response] of [
    ['Please find any errors','{"question":"Check formulas"}'],
    ['Gross by Section, largest to smallest','{"question":"Gross by Section, smallest to largest"}'],
    ['Average Gross by Section','{"question":"Gross by Section"}'],
    ['Check Gross >= 5 for Receipt VS-1002','{"question":"Check Gross = 5 for Receipt VS-1002"}'],
    ['Check Gross = 5 for Receipt VS-1002','{"question":"What if Gross were 5 for Receipt VS-1002?"}'],
    ['Check Gross = 5 for Seats 2','{"question":"Check Gross = 2 for Seats 5"}'],
    [q,'{"question":"Read A1:A9"}'],[q,'{"question":"Price by Section"}'],
    [q,'{"question":"Gross by Section","apply":true}'],[q,'<img src=error>'],
    [q,'{"question":"Gross by Section\\u202e"}'],['What if Seats were 5 for Receipt VS-1002?',
      '{"question":"What if Seats were 7 for Receipt VS-1002?"}'],
    ['Read Gross for Receipt VS-1002','{"question":"What if Seats were 4 for Receipt VS-1002?"}']
  ]){
    await run(value=>rewriteTest.reply=value,response);await ask(text);
    await p.waitForFunction(()=>document.querySelector('.aq-suggestion [role=status]')?.textContent?.includes('Rephrasing')===false);
    assert.equal(await host.locator('img').count(),0);assert.equal(await btn('Use suggestion').count(),0);
    assert.equal(await query.inputValue(),text);await click('Cancel');
  }
  await run(()=>{rewriteTest.pending=true;rewriteTest.reply='{"question":"Gross by Section"}'});
  for(const cancel of [
    ()=>click('Cancel'),()=>query.fill('Different question'),
    ()=>desk.getByLabel('Question source',{exact:true}).selectOption({index:0}),
    ()=>press('Escape')
  ]){
    await run(()=>rewriteTest.aborted=false);
    await ask(q);await status(/Rephrasing on this device/);
    await p.waitForFunction(()=>rewriteTest.creates>rewriteTest.done);
    await cancel();await p.waitForFunction(()=>rewriteTest.aborted&&rewriteTest.creates===rewriteTest.done);
    assert.equal(await btn('Use suggestion').count(),0);
  }
  await run(()=>{delete window.LanguageModel;Object.defineProperty(window,'LanguageModel',{value:undefined,configurable:true});agentWorkbench('questions')});
  assert.equal(await btn('Rephrase…').count(),0);
  await query.fill('Read E3');await click('Ask');assert.match(await desk.locator('.aq-lead').innerText(),/\$48/);
  assert.deepEqual(requests,[]);assert.equal(await run(()=>serializeBook()),original);
},{offline:true});
