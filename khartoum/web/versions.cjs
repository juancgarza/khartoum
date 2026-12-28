'use strict';
const fs=require('node:fs'),{resolve}=require('node:path');
require('./harness.cjs')('Record comparison · sort, change, overwritten formula, Excel report and checked correction',
async({p,run,assert,go,menu,press,openFile})=>{
  const traffic=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))traffic.push(r.url())});
  const desk=p.locator('.agent-workbench[open]'),field=name=>desk.getByLabel(name,{exact:true});
  const btn=name=>desk.getByRole('button',{name,exact:true}),click=name=>btn(name).click({timeout:5500});
  const problem=()=>desk.locator('.problem').innerText();
  const snapshot=()=>run(()=>[serializeBook(),undo.length]);
  const shot=async tag=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/records-'+tag+'.png'});
  };
  const saved=async name=>{
    const pending=p.waitForEvent('download');await click(name);return fs.readFileSync(await (await pending).path());
  };
  const earlier=resolve(__dirname,'../examples/Matinee.xlsx');
  const sample=process.env.KH_VERSION_EXAMPLES;
  function write(name,buffer){
    if(!sample)return;
    if(name.endsWith('.xlsx')){
      const {zipSync,unzipSync}=require('fflate');
      buffer=zipSync(unzipSync(new Uint8Array(buffer)),{mtime:new Date(2000,0,1)});
    }
    fs.writeFileSync(resolve(sample,name),buffer);
  }
  const upload=async()=>{
    const pending=p.waitForEvent('filechooser');
    await click('Choose earlier file…');await (await pending).setFiles(earlier);await btn('Change file…').waitFor();
  };
  const compare=async()=>{
    await click('Compare records');assert.equal(await problem(),'');
    await desk.locator('.vr-counts').waitFor({timeout:6000});
  };
  await run(()=>{
    const next=matineeWorkbook(),s=next.sheets[1];
    next.name='Matinee-Revised';next.index=1;
    s.rows[2][2]='5';s.rows[1][4]='54';
    s.rows.splice(1,s.rows.length-1,...s.rows.slice(1).reverse());
    loadBook(next);
  });
  await go('Orders!E22');
  assert.deepEqual(await run(()=>[valueAt(2,21),valueAt(4,21),valueAt(4,22)]),['5','120','54']);
  const initial=await snapshot();
  const bytes=Buffer.from(await run(()=>toBase64(excelBytes())),'base64');
  write('Matinee-Revised.khartoum',initial[0]+'\n');
  write('Matinee-Revised.xlsx',bytes);
  if(process.env.AUDIT_OUT)fs.writeFileSync(resolve(process.env.AUDIT_OUT,'Matinee-Revised.xlsx'),bytes);
  await menu('Review','Compare records…');
  await shot('initial');
  assert(await btn('Compare records').isDisabled());
  await upload();assert.equal(await problem(),'');await shot('setup');
  assert.equal(await field('Role for Receipt').inputValue(),'key');
  await field('Role for Receipt').selectOption('field');await click('Compare records');
  assert.match(await problem(),/one to four keys/);
  await field('Role for Receipt').selectOption('key');
  await compare();
  const metrics=()=>desk.locator('.vr-counts b').allTextContents();
  assert.deepEqual(await metrics(),['21 / 22','22','2','1']);
  await shot('changed');
  assert.match(await desk.locator('.vr-detail').innerText(),/Receipt = VS-1002.*Row 3.*Row 22.*Seats.*Gross.*\$48.*\$120/s);
  assert.equal(await btn('Review restoring Gross').count(),0);
  await click('Edit comparison');await field('Compare relative formulas too').check();await compare();
  assert.deepEqual(await metrics(),['20 / 22','22','3','2']);
  assert.match(await desk.locator('.vr-detail').innerText(),/Formula changed.*=\[@Seats\]\*\[@Price\].*No formula/s);
  await shot('formula');
  await desk.locator('.vr-item').first().focus();await press('ArrowDown');
  assert.match(await desk.locator('.vr-detail').innerText(),/VS-1002/);
  await press('Home');assert.equal(await desk.locator('.vr-item').first().getAttribute('aria-pressed'),'true');
  const recipe=await saved('Save recipe');write('Matinee-Changes.khrecipe.json',recipe);
  const rules=JSON.parse(recipe);
  assert.equal(rules.steps[0].tool,'compare_records');assert(rules.steps[0].args.attached);
  assert.doesNotMatch(recipe.toString(),/VS-100|Matinee|\.xlsx|=\[@/);
  const data=await saved('Excel report');
  const parsed=await run(text=>{
    const file=fromExcel(fromBase64(text),'Changes');
    return {names:file.sheets.map(s=>s.name),rows:file.sheets.map(s=>s.rows.length),all:JSON.stringify(file.sheets.map(s=>s.rows))};
  },data.toString('base64'));
  assert.deepEqual(parsed.names,['Review','Records','Cells','Rows']);
  assert.deepEqual(parsed.rows.slice(1),[27,8,49]);
  assert.doesNotMatch(parsed.all,/VS-100|Circle|Stalls|=\[@/);
  if(process.env.AUDIT_OUT)fs.writeFileSync(resolve(process.env.AUDIT_OUT,'ChangeSummary.xlsx'),data);
  await field('Include IDs and values in Excel').check();
  const full=await saved('Excel report');
  if(process.env.AUDIT_OUT)fs.writeFileSync(resolve(process.env.AUDIT_OUT,'ChangeDetails.xlsx'),full);
  write('Matinee-Changes.xlsx',full);
  const report=await run(text=>fromExcel(fromBase64(text),'Changes').sheets.map(s=>s.rows),full.toString('base64'));
  assert.match(JSON.stringify(report[1]),/VS-1002/);assert.doesNotMatch(JSON.stringify(report),/=\[@/);
  await field('Record status').selectOption('moved');await click('Next');
  assert.equal(await desk.locator('.vr-item').count(),9);await click('Previous');
  await field('Find ID').fill('1002');await shot('selected');
  await p.setViewportSize({width:390,height:844});
  assert(await desk.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await shot('narrow');await p.setViewportSize({width:1320,height:884});
  await click('Review restoring Seats');
  assert.equal(await problem(),'');assert(await btn('Apply 1 input').isDisabled());
  await click('Run checks');assert.match(await desk.innerText(),/Now 3 of 5.*Proposed 5 of 5 passed/s);
  await shot('gate');assert.deepEqual(await snapshot(),initial);
  await click('Back');assert.equal(await field('Find ID').inputValue(),'1002');
  await click('Review restoring Seats');await click('Run checks');await click('Apply 1 input');
  await desk.waitFor({state:'detached'});
  assert.deepEqual(await run(()=>[valueAt(2,21),valueAt(4,21)]),['2','48']);
  await press('Control+z');assert.deepEqual(await snapshot(),initial);
  await menu('Review','Compare records…');await click('Use original Matinee');await compare();
  assert.deepEqual(await metrics(),['21 / 22','22','2','1']);
  await click('Orders!C22');assert.equal(await p.inputValue('#address'),'C22');
  await openFile('Matinee-Revised.xlsx',bytes);
  await p.waitForFunction(()=>book.name==='Matinee-Revised'&&book.sheets.length===3);
  await go('Orders!F22');await menu('Review','Compare records…');await upload();
  await field('Compare relative formulas too').check();await compare();
  assert.deepEqual(await metrics(),['20 / 22','22','3','2']);
  await click('Open in recipes');assert.match(await desk.innerText(),/Matinee.xlsx/);
  await desk.getByRole('checkbox',{name:/Allow formula comparisons/}).check();
  await click('Run recipe');await btn('Edit recipe').waitFor();
  assert.match(await desk.innerText(),/20 of 22 checks passed/);
  assert.deepEqual(traffic,[]);
},{offline:true});
