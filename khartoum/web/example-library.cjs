'use strict';
require('./harness.cjs')('Offline example gallery, previews, shortcuts and safe undo',
async({p,run,assert,press,click,go})=>{
  await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  const cases=[
    ['Steeplechase','B8','$8,124'],['Grandstand','B2','$18,068'],
    ['Paddock','H3','237'],['Gatehouse','B4','$1,320'],['Silks','A3','Sirocco  93'],
    ['Tack Room','B2','$9,073'],['Khartoum formula lab','F7','$240'],['Stable budget','D2','$4,280'],['Box Office','B9','$314'],
    ['Weekend','B2:E8','2,540'],['Matinee','B5','$2,358'],['Projector','G5','$1,030'],['Continuity','D9:G20','$360'],['Turnstile','H5','$192'],['Encore','E5','$1,080'],['Intermission','E5','MX$36,000'],['Standby','A7','$432'],['Nightfall','E5','3'],['Penny','E9:E11','$0.01']
  ];
  const gallery=p.getByRole('dialog',{name:'Example gallery'});
  const open=async()=>{await p.click('#file');await click('Example gallery…');await gallery.waitFor()};
  const command=async text=>{await press('F1');await p.getByLabel('Find command').fill(text);await press('Enter')};
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-gallery-'+name+'.png'})};
  const state=()=>run(()=>[book._id,serializeBook(),$('address').value,valueAt(3,9),undo.length,book.index]);
  const check=async i=>{
    assert.equal(await gallery.locator('.problem').textContent(),'');
    assert.equal(await gallery.locator('.example-metric b').textContent(),cases[i][2]);
    assert.equal(await gallery.locator('.example-steps li').count(),2);
    assert.doesNotMatch(await gallery.getByRole('img').getAttribute('aria-label'),/NaN/);
    assert.equal(await gallery.evaluate(el=>el.scrollWidth<=el.clientWidth+1),true);
  };
  const submit=async i=>{
    await gallery.getByRole('button',{name:'Open example'}).click();
    await gallery.waitFor({state:'hidden'});
    assert.deepEqual(await run(()=>[book.name,$('address').value]),cases[i].slice(0,2));
    const errors=await run(()=>model.results.flatMap(t=>[...t.cells.values()].filter(c=>c.type===16).map(c=>c.text)));
    assert.deepEqual(errors,cases[i][0]==='Intermission'?Array(13).fill('#DIV/0!'):cases[i][0]==='Standby'?Array(4).fill('#SPILL!'):[]);
  };
  await go('D2');await p.keyboard.type('2222');await press('Enter');
  const start=await state();
  assert.equal(start[3],'4702');
  await command('example gallery');await gallery.waitFor();
  assert.equal(await gallery.getByRole('tab').count(),cases.length);
  await check(0);await shot('wide');
  for(let i=1;i<cases.length;i++){await press('ArrowDown');await check(i)}
  await press('ArrowDown');await check(0);
  await press('End');await check(cases.length-1);
  await press('Home');await check(0);
  await press('Escape');assert.deepEqual(await state(),start);
  for(let i=0;i<cases.length;i++){
    await open();
    await gallery.getByRole('tab').nth(i).click();await check(i);
    assert.deepEqual(await state(),start);
    if(i===3){
      const coords=await gallery.locator('.example-bars i').evaluateAll(items=>items.map(t=>t.getBoundingClientRect().top));
      assert.ok(coords[0]>coords[1]);await shot('loss');
    }
    await submit(i);
    assert.notEqual(await run(()=>book._id),start[0]);
    await press('Control+z');assert.deepEqual(await state(),start);
  }
  await command('steeplechase');
  assert.deepEqual(await run(()=>[book.name,$('address').value,valueAt(2,2)]),['Steeplechase','B8','8124']);
  await press('Control+z');assert.deepEqual(await state(),start);
  await p.setViewportSize({width:390,height:844});
  await open();
  const pick=gallery.getByLabel('Example workbook');
  for(let i=0;i<cases.length;i++){
    await pick.selectOption(String(i));await check(i);
    if(i===0)await shot('phone');
    if(i===cases.length-1)await shot('last');
  }
  await run(()=>{document.documentElement.dataset.theme='paper'});
  await p.setViewportSize({width:320,height:540});
  await pick.selectOption('3');await check(3);await shot('small');
  assert.equal(await gallery.locator('.primary').evaluate(el=>el.getBoundingClientRect().bottom<=innerHeight),true);
  await submit(3);await press('Control+z');assert.deepEqual(await state(),start);
},{offline:true});
