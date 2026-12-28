'use strict';
const fs=require('node:fs'),{unzipSync,zipSync,strFromU8,strToU8}=require('fflate');
require('./harness.cjs')('Excel text versions, preview privacy, pending edits, undo and XLSX round trips',
async({p,menu,run,assert,press,exportFile,openFile})=>{
  const choose=async version=>{
    await menu('Audit','Compatibility version…');
    await panel.getByLabel('Compatibility version').selectOption(String(version));
  };
  const panel=p.getByRole('dialog',{name:'Compatibility version'});
  const action=name=>panel.getByRole('button',{name,exact:true});
  const apply=async()=>{await action('Apply & recalculate').click();await panel.waitFor({state:'hidden'})};
  const preview=async()=>{
    await action('Preview changes').click();
    await panel.locator('.office-changes').waitFor();
  };
  const check=v=>run(()=>[model.compatibilityVersion,...[2,3,4,5,6,7,8].map(col=>model.getCell(0,2,col).text)])
    .then(actual=>assert.deepEqual(actual,v===1?[1,'4','\ud83d','4','3','A♥\udc0eB','A🐎','40']:[2,'3','🐎','3','2','A♥B','A🐎','30']));
  const snap=()=>run(()=>[serializeBook(),undo.length,redo.length,$('address').value,model.pendingCalculation?.size]);
  const save=async name=>{
    const bytes=await exportFile('Excel workbook (.xlsx)');
    if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/'+name+'.xlsx',bytes);
    return bytes;
  };
  const reopen=async(name,bytes)=>{
    await openFile(name+'.xlsx',bytes);await p.waitForFunction(name=>book.name===name,name);
  };
  const shot=async name=>{
    if(process.env.AUDIT_OUT&&process.env.SHOTS)await p.screenshot({path:process.env.AUDIT_OUT+'/'+name+'.png'});
  };
  await run(()=>{
    const data=sheet('Text',[
      ['Input','Length','Middle','Find','Search','Replace','Left','Total'],
      ['A🐎B','=LEN(A2)','=MID(A2,2,1)','=FIND("B",A2)','=SEARCH("?b",A2)','=REPLACE(A2,2,1,"♥")','=LEFT(A2,2)','=B2*10'],
      ['🐎️','=LEN(A3)']
    ]);
    const hidden=sheet('Private',[['="do not reveal "&LEN(Text!A2)']]);
    hidden.hidden=true;
    loadBook({name:'Unicode',index:0,sheets:[data,hidden],region:'es-MX'});
  });
  await check(2);
  const before=await snap();
  await choose(1);await preview();
  assert.deepEqual(await snap(),before);
  assert.match(await panel.innerText(),/8 changes/);
  assert.doesNotMatch(await panel.innerText(),/Private|do not reveal/);
  assert.equal(await panel.locator('.office-changes tbody tr').count(),7);
  await shot('compatibility-desktop');
  await press('Escape');assert.deepEqual(await snap(),before);
  await choose(1);await apply();await check(1);
  await press('Control+z');await check(2);
  await press('Control+y');await check(1);
  const legacy=await save('VersionOne');
  assert.doesNotMatch(strFromU8(unzipSync(legacy)['xl/workbook.xml']),/workbookCompatibilityVersion/);
  await reopen('Older',legacy);await check(1);
  await p.setViewportSize({width:390,height:844});
  await run(()=>compatibilityVersionPanel());
  await panel.getByLabel('Compatibility version').selectOption('2');await preview();
  assert.match(await panel.innerText(),/Saved Excel results/);
  assert.equal(await panel.evaluate(el=>el.scrollWidth<=el.clientWidth+1&&el.getBoundingClientRect().width<=innerWidth),true);
  await shot('compatibility-mobile');
  await apply();await check(2);
  await p.setViewportSize({width:1320,height:884});
  const modern=await save('VersionTwo'),files=unzipSync(modern),xml=strFromU8(files['xl/workbook.xml']);
  assert.match(xml,/D14903EA-33C4-47F7-8F05-3474C54BE107/);
  assert.match(xml,/setVersion="2"/);assert.match(xml,/warnBelowVersion="2"/);
  assert.equal(xml.match(/<extLst\b/g)?.length,1);
  files['xl/workbook.xml']=strToU8(xml.replaceAll('xlwcv:','v:').replace('xmlns:xlwcv','xmlns:v'));
  await reopen('Modern',Buffer.from(zipSync(files)));await check(2);
  assert.deepEqual(await run(()=>[book.region,book.warnBelowVersion,model.compatibilityVersion]),['es-MX',2,2]);
  await run(()=>loadBook(JSON.parse(serializeBook())));await check(2);
  assert.equal(await run(()=>{
    try{validateWorkbook({...book,compatibilityVersion:'1'});return false}catch{return true}
  }),true);
  await run(()=>{
    loadBook({name:'Deferred',index:0,compatibilityVersion:1,calculation:{...calculationDefaults,mode:'manual',onSave:false},
      sheets:[sheet('Stage',[['abc','=LEN(A1)','=B1*10']])]});
    writeCells(()=>set(0,0,'A🐎'));
  });
  const pending=await snap();assert.equal(pending.at(-1),2);
  await choose(2);await preview();assert.deepEqual(await snap(),pending);
  assert.match(await panel.innerText(),/pending edits/);
  await apply();
  assert.equal(await run(()=>valueAt(2,0)),'20');
  await press('Control+z');
  assert.equal(await run(()=>valueAt(2,0)),'30');
  assert.equal((await snap()).at(-1),2);
});
