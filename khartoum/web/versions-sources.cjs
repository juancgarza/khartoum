'use strict';
const fs=require('node:fs'),{resolve}=require('node:path'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Record sources · links from history, mapped ranges, missing IDs, grants and literal data',
async({p,run,assert,menu,press,go,click})=>{
  const desk=p.locator('.agent-workbench[open]'),field=name=>desk.getByLabel(name,{exact:true});
  const btn=name=>desk.getByRole('button',{name,exact:true}),act=name=>btn(name).click({timeout:5500});
  const issue=()=>desk.locator('.problem').innerText();
  const panel=p.getByRole('dialog',{name:'Compare cells'});
  const snap=()=>run(()=>[serializeBook(),undo.length]);
  const shot=async name=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/versions-'+name+'.png'});
  };
  const download=async name=>{
    const pending=p.waitForEvent('download');await act(name);
    return fs.readFileSync(await (await pending).path());
  };
  const compare=async counts=>{
    await act('Compare records');assert.equal(await issue(),'');
    assert.deepEqual(await desk.locator('.vr-counts b').allTextContents(),counts);
  };
  const byID=()=>panel.getByRole('button',{name:'Compare records…'}).click({timeout:5000});
  await run(()=>loadBook(matineeWorkbook()));await go('Orders!C3');await run(()=>createVersion('Before'));
  await press('5');await press('Enter');await run(()=>storageState.pending);
  assert.equal(await run(()=>valueAt(4,2)),'120');
  const current=await snap();
  await p.click('#file');await click('Version history…');
  await p.getByRole('button',{name:'Compare Before',exact:true}).click();
  await byID();await compare(['21 / 22','0','2','1']);
  assert.match(await desk.innerText(),/VS-1002/);
  await act('Open in recipes');await act('Run recipe');await btn('Edit recipe').waitFor();
  assert.match(await desk.innerText(),/21 of 22 checks passed/);
  await press('Escape');assert.deepEqual(await snap(),current);

  await p.click('#file');await click('Compare with file…');
  await p.setInputFiles('#upload',resolve(__dirname,'../examples/Matinee.xlsx'));
  await byID();await compare(['21 / 22','0','2','1']);
  await act('Recipes');await act('Inspect');await act('Compare records');await act('Add to recipe');
  const recipe=JSON.parse(await download('Save recipe'));
  assert.deepEqual(recipe.steps.map(s=>s.tool),['overview','error_cells','compare_records']);
  assert(!JSON.stringify(recipe).includes('Matinee'));
  await act('Inspect');await act('Compare records');await act('Edit comparison');await act('Remove file');
  await act('Use original Matinee');await compare(['21 / 22','0','2','1']);await act('Add to recipe');
  assert.match(await issue(),/different baseline/);
  await press('Escape');assert.deepEqual(await snap(),current);

  await run(()=>{
    const s=sheet('Old data',[['Código','Cost','Description','Line'],['X','2','abc','1'],['X','2','def','2'],
      ['Y','3','ghi','3'],['','5','abc','4'],['Z','8','ghi','5'],['7','8','ghi','6']]);
    const t=sheet('New',[['ID','Line','Description','Amount'],['X','2','def','2.005'],['X','1',"'=SUM(10,20)",'2'],
      ['Y','3','ghi','3'],['new','4','abc','5'],['','5','def','8'],["'7",'6','ghi','8']]);
    loadBook({name:'ID mappings',index:1,sheets:[s,t]});selectRect([0,0,3,6]);
  });
  const before=await snap();
  await menu('Review','Compare records…');
  await field('Earlier table').selectOption('');
  await field('Earlier range').fill("'Old data'!A1:D7");
  assert(await btn('Compare records').isDisabled());
  await act('Read headings');assert.equal(await issue(),'');
  await field('Earlier field for ID').selectOption('Código');
  await field('Role for ID').selectOption('key');
  await field('Earlier field for Amount').selectOption('Cost');
  await field('Numeric tolerance').fill('0.01');
  await shot('map');
  await compare(['1 / 8','0','0','7']);
  await field('Record status').selectOption('duplicate');
  assert.match(await desk.locator('.vr-detail').innerText(),/More than one row.*Earlier.*2.*Current.*2/s);
  await field('Record status').selectOption('invalid_key');
  assert.equal(await desk.locator('.vr-item').count(),2);
  await act('Edit comparison');await field('Role for Line').selectOption('key');
  await compare(['2 / 9','2','1','7']);
  await field('Record status').selectOption('changed');
  assert.match(await desk.locator('.vr-detail').innerText(),/=SUM\(10,20\)/);
  assert.equal(await desk.locator('.vr-fixes').count(),0);
  await field('Include IDs and values in Excel').check();
  const report=await download('Excel report');
  const xml=Object.entries(unzipSync(new Uint8Array(report))).filter(([name])=>name.endsWith('.xml')).map(([,b])=>strFromU8(b)).join('');
  assert.match(xml,/=SUM\(10,20\)/);assert.doesNotMatch(xml,/<f[ >]/);
  if(process.env.AUDIT_OUT)fs.writeFileSync(resolve(process.env.AUDIT_OUT,'RecordSources.xlsx'),report);
  const paired=JSON.parse(await download('Save recipe')).steps[0].args;
  assert.equal(paired.attached,false);
  assert.deepEqual(paired.before.keys,['Código','Line']);assert.deepEqual(paired.after.keys,['ID','Line']);
  await act('Open in recipes');await act('Run recipe');await btn('Edit recipe').waitFor();
  assert.match(await desk.innerText(),/2 of 9 checks passed/);
  await press('Escape');assert.deepEqual(await snap(),before);
  await run(()=>{book.sheets[0].hiddenRows=[3]});
  await menu('Review','Compare records…');await field('Earlier table').selectOption('');
  await field('Earlier range').fill("'Old data'!A1:D7");await act('Read headings');
  assert.match(await issue(),/hidden|filtered/);assert(await btn('Compare records').isDisabled());
  await press('Escape');
},{offline:true});
