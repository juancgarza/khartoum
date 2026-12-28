'use strict';
const fs=require('node:fs'),{resolve}=require('node:path'),{zipSync,unzipSync,strFromU8,strToU8}=require('fflate');
require('./harness.cjs')('Explain a change · mismatched saved totals, strict refusal, private cache values and batch evidence',
async({p,run,assert,menu,openFile,go})=>{
  const original=name=>fs.readFileSync(resolve(__dirname,'../examples/Encore'+name+'.xlsx'));
  const files=unzipSync(original('-Earlier')),key='xl/worksheets/sheet1.xml';
  files[key]=strToU8(strFromU8(files[key]).replace('<v>1200</v>','<v>826532</v>'));
  const changed=Buffer.from(zipSync(files)),current=original('');
  const desk=p.locator('.agent-workbench[open]');
  const press=name=>desk.getByRole('button',{name,exact:true}).click({timeout:5000});
  const permit=desk.getByRole('checkbox',{name:/Allow formula access/});
  const strict=desk.getByRole('checkbox',{name:/Require matching saved results/});
  await p.waitForFunction(()=>window.khartoumReady);
  await openFile('Later.xlsx',current);await p.waitForFunction(()=>book.importKind==='xlsx');
  await go('Settlement!E5');
  const state=()=>run(()=>[serializeBook(),undo.length]);
  const baseline=await state();
  await menu('Review','Explain a change…');
  await desk.getByLabel('Baseline workbook').setInputFiles({name:'Older.xlsx',mimeType:'application/octet-stream',buffer:changed});
  await strict.check();await permit.check();await press('Explain change');
  await desk.getByText(/Both files must have a saved result/).waitFor({timeout:20000});
  assert.equal(await desk.locator('.ch-results').count(),0);
  assert.doesNotMatch(await desk.innerText(),/826532/);
  await permit.check();await strict.uncheck();await press('Explain change');
  await desk.locator('.ch-warning').waitFor({timeout:30000});
  assert.match(await desk.locator('.ch-warning').innerText(),/Earlier different · Current matched/);
  assert.match(await desk.locator('.ch-lead').innerText(),/−\$120.00/);
  assert.doesNotMatch(await desk.innerText(),/826532/);
  const exporting=p.waitForEvent('download');
  await press('Excel report');
  const evidence=unzipSync(fs.readFileSync(await (await exporting).path()));
  const xml=Object.entries(evidence).filter(([name])=>name.endsWith('.xml')).map(([,raw])=>strFromU8(raw)).join('\n');
  assert.match(xml,/Earlier different · Current matched/);
  assert.doesNotMatch(xml,/826532|Later\.xlsx|Older\.xlsx/);
  const batch=await run(async([a,b])=>{
    const earlier=new File([fromBase64(a)],'Older.xlsx'),later=new File([fromBase64(b)],'Later.xlsx');
    const ref=await agentBaselineBytes(earlier);
    const check=requireSaved=>agentRunFiles([later],changeRecipe('Settlement!E5',false,requireSaved),
      true,new AbortController().signal,()=>{},true,ref);
    const ok=await check(false),strict=await check(true);
    const saved=agentBatchWorkbook(ok,false).sheets.find(s=>s.name==='Changes').rows[5];
    return {saved,details:agentBatchExport(ok,false),errors:strict.totals.errors};
  },[changed.toString('base64'),current.toString('base64')]);
  assert.equal(batch.errors,1);
  assert.deepEqual(batch.saved.slice(-3),['Matched','different','matched']);
  assert.doesNotMatch(JSON.stringify(batch),/826532|1080|1200|Settlement|Later|Older/);
  assert.deepEqual(await state(),baseline);
},{offline:true});
