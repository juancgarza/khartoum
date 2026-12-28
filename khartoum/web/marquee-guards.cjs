'use strict';
const fs=require('node:fs'),{join}=require('node:path');
const {strToU8,strFromU8,unzipSync,zipSync}=require('fflate');

require('./harness.cjs')('Saved links · stale reviews, risk consent, rollback, scoped tool sessions and literal text',
async({p,run,assert,openFile,menu,press,exportFile})=>{
  const sample=fs.readFileSync(join(__dirname,'../examples/Marquee.xlsx'));
  const outbound=[];
  p.on('request',r=>{if(/^https?:/i.test(r.url()))outbound.push(r.url())});
  function edit(...changes){
    const files=unzipSync(sample);
    for(const [part,pattern,next] of changes){
      const name='xl/'+(part?'externalLinks/externalLink'+part+'.xml':'worksheets/sheet1.xml');
      const a=strFromU8(files[name]),b=a.replace(pattern,next);
      assert.notEqual(a,b);files[name]=strToU8(b);
    }
    return Buffer.from(zipSync(files));
  }
  const load=async(name,bytes)=>{
    await openFile(name+'.xlsx',bytes);await p.waitForFunction(n=>book.name===n,name);
  };
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click({timeout:6000});
  const field=name=>desk.getByLabel(name,{exact:true});
  const close=async()=>{await press('Escape');await desk.waitFor({state:'detached'})};
  const show=async()=>{await p.click('#agent');await click('Review saved sources');await click('Preview saved inputs')};
  const command=async line=>{
    await field('Tool command').fill(line);await click('Run command');return desk.locator('.problem').innerText();
  };
  await load('Original',sample);
  const before=await run(()=>serializeBook());
  await menu('Review','Tool session…');
  const grant=field('Allow previews using saved inputs inside this XLSX');
  assert(!await grant.isChecked());
  await click('Start local session');
  assert.match(await command('/preview_links'),/unavailable/);
  await close();
  await menu('Review','Tool session…');await grant.check();await click('Start local session');
  assert.equal(await command('/check_links Settlement'),'');
  assert.equal(await command('/preview_links Settlement'),'');
  await desk.getByText(/2 saved sources/).first().waitFor();
  const result=desk.locator('.aw-command-card[open]');
  assert.match(await result.innerText(),/2 saved sources.*0 → 29 of 29/s);
  assert.doesNotMatch(await result.innerText(),/Counts|Rates|2924|Auditorium/);
  const download=p.waitForEvent('download');await click('Save recipe');
  const saved=JSON.parse(fs.readFileSync(await (await download).path()));
  assert.deepEqual(saved.steps,[{tool:'check_links',args:{sheet:'Settlement'}}]);
  await close();
  assert.equal(await run(()=>serializeBook()),before);
  const checks=await run(()=>{
    const refusal=fn=>{try{fn()}catch(e){return e.message}return ''};
    const stop={};
    const review=reviewAgentLinks({});
    stop.consent=refusal(()=>applyReviewedLinks(review));
    review.plan.sources[0].snapshot.cells.set('B2','999');
    stop.inputs=refusal(()=>applyReviewedLinks(review,{sources:true}));
    const other=reviewAgentLinks({});
    other.edits[0].next='=99';
    stop.edits=refusal(()=>applyReviewedLinks(other,{sources:true}));
    const altered=reviewAgentLinks({});
    altered.test.results[0].cells.delete(4*maxCols+4);
    const count=undo.length;
    stop.result=refusal(()=>applyReviewedLinks(altered,{sources:true}));
    stop.same=undo.length===count&&book.sheets.length===1;
    const stale=reviewAgentLinks({});
    change(()=>put(current(),9,12,'new'));
    stop.stale=refusal(()=>applyReviewedLinks(stale,{sources:true}));
    return stop;
  });
  assert.match(checks.consent,/Confirm/);
  assert.match(checks.inputs,/changed/);assert.match(checks.edits,/changed/);
  assert.match(checks.result,/rolled back/);assert(checks.same);
  assert.match(checks.stale,/workbook changed/);
  await press('Control+z');assert.equal(await run(()=>serializeBook()),before);
  const scope=await run(()=>{
    const out={};
    change(()=>{book.sheets.push(sheet('Other',[['1']]));current().hiddenRows=[8]});
    const preview=opts=>agentSession({savedLinks:true,...opts}).call('preview_links');
    const limited=preview({sheets:['Other']});
    out.other=[limited.linked,limited.values,limited.comparison];
    const a=reviewAgentLinks({sheet:'Settlement'});
    out.hidden=[a.report.linked,a.report.values,a.plan.sources.some(s=>s.snapshot?.cells.has('B2'))];
    change(()=>{current().protection={sheet:true}});
    const b=preview();
    out.protected=[b.linked,b.excluded,b.sources,b.unresolved];
    change(()=>{book.structure={lockStructure:true}});
    try{preview()}catch(e){out.lock=e.message}
    return out;
  });
  assert.deepEqual(scope.other,[0,0,null]);
  assert.deepEqual(scope.hidden,[7,10,false]);
  assert.deepEqual(scope.protected,[7,7,0,7]);
  assert.match(scope.lock,/structure/);
  await load('Compromised',edit([1,'sheetId="0"','sheetId="0" refreshError="1"'],
    [2,/<cell r="B6".*?<\/cell>/,''],[0,/(<c r="C9"[^>]+)t="n"(<f|><f>.*?<\/f>)<v>42<\/v>/,'$1t="e"$2<v>#VALUE!</v>']));
  const gaps=await run(()=>{
    const r=reviewAgentLinks({});
    let denied=false;
    try{applyReviewedLinks(r,{sources:true})}catch{denied=true}
    return [r.report.comparison.savedErrorsToValues,r.report.missingPoints,r.report.refreshErrors,denied];
  });
  assert.deepEqual(gaps,[1,1,1,true]);
  await show();
  await btn('Reconnect 9 formulas').waitFor();
  const conflicts=desk.getByRole('table',{name:'Conflicting results'});
  assert.match(await conflicts.innerText(),/Saved in Excel.*Settlement!C9\s+#VALUE!\s+#REF!\s+42/s);
  assert.match(await desk.innerText(),/1 saved source\..*1 directly referenced cell has no saved value.*1 saved error would become a value/s);
  const consent=desk.getByRole('checkbox',{name:/Copy these saved inputs/});
  await consent.check();
  assert(await btn('Reconnect 9 formulas').isDisabled());
  await desk.getByRole('checkbox',{name:/I reviewed the warnings/}).check();
  assert(await btn('Reconnect 9 formulas').isEnabled());
  if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'marquee-risk.png')});
  await close();
  await load('Literal',edit([2,'<cell r="B6" t="n"><v>0.15','<cell r="B6" t="str"><v>=1+1']));
  await run(()=>applyReviewedLinks(reviewAgentLinks({}),{sources:true,issues:true}));
  const literal=()=>run(()=>{switchTo(2);return [current().rows[5][1],valueAt(1,5)]});
  assert.deepEqual(await literal(),["'=1+1",'=1+1']);
  const out=await exportFile('Excel workbook (.xlsx)');
  await load('Returned',out);
  assert.deepEqual(await literal(),["'=1+1",'=1+1']);
  assert.deepEqual(outbound,[]);
});
