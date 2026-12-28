'use strict';
const {writeFileSync,mkdirSync}=require('node:fs');
const {join,resolve}=require('node:path');
const {pathToFileURL}=require('node:url');
// Exhaustive enumeration is deliberately independent of the Blood optimizer.
function optimum(capacity){
  let best=-1,choices=[];
  for(let lawn=0;lawn<=250;lawn++)for(let rail=0;rail<=128;rail++)for(let club=0;club<=103;club++){
    if(lawn+rail+club>capacity-320||lawn+3*rail+5*club>651||rail+3*club>215)continue;
    const margin=28*lawn+55*rail+92*club;
    if(margin>best){best=margin;choices=[]}
    if(margin===best)choices.push([lawn,rail,club]);
  }
  return {best,choices};
}
require('./harness.cjs')('Steeplechase model, reservations, release plan and offline Solver',
async({p,browser,run,assert,go,press,menu,openFile,exportFile})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  await run(()=>openSteeplechase());
  const snapshot=()=>run(()=>[valueAt(0,2),valueAt(2,2),valueAt(4,2),valueAt(6,2),
    ...[1,2,3].map(x=>valueAt(x,6)),...[1,2,3].map(x=>valueAt(x,7)),...[6,7,8].map(y=>valueAt(7,y))]);
  const first=['502','8124','20760','On sale','180','100','40','100','60','22','108','261','89'];
  assert.deepEqual(await snapshot(),first);
  assert.equal(await p.inputValue('#size'),'15');
  const source=await run(()=>serializeBook());
  const calc=optimum(610);
  assert.deepEqual(calc,{best:13330,choices:[[145,110,35]]});
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)writeFileSync(join(process.env.AUDIT_OUT,'Steeplechase.xlsx'),bytes);
  const results=await run(()=>{
    const state=stageMacro(book.macros[0].source);
    return state.next.sheets[0].rows[7].slice(1,4).map(Number);
  });
  assert.deepEqual(results,calc.choices[0]);
  const solve=async(page,answer)=>{
    const dialog=page.locator('dialog.solver-panel');
    const hit=name=>dialog.getByRole('button',{name,exact:true}).click();
    await hit('Solve');
    await page.waitForFunction(()=>document.querySelector('.solver-panel .primary')?.textContent!=='Solving…');
    assert.equal(await dialog.locator('.problem').textContent(),'');
    const proposed=await dialog.locator('.solver-result strong').textContent();
    assert.equal(+proposed.replace(/[$,]/g,''),answer.best);
    assert.equal(await page.evaluate(()=>valueAt(2,2)),'8124');
    await hit('Apply solution');
    const [margin,...choices]=await page.evaluate(()=>[+valueAt(2,2),...[1,2,3].map(x=>+valueAt(x,7))]);
    assert.equal(margin,answer.best);
    assert.ok(answer.choices.some(c=>c.every((v,j)=>v===choices[j])));
  };
  await menu('Data','Solver…');await solve(p,calc);
  assert.deepEqual(await snapshot(),['610','13330','20760','Sold out','180','100','40','145','110','35','0','1','0']);
  await press('Control+z');assert.deepEqual(await snapshot(),first);
  await go('G7');await press('5');await press('9');await press('0');await press('Enter');
  await menu('Data','Solver…');await solve(p,optimum(590));
  await press('Control+z');await press('Control+z');assert.deepEqual(await snapshot(),first);
  // Check the measures directly so a broken model cannot pass via IFERROR.
  const measure=await run(()=>{
    writeCells(()=>{
      set(9,1,'=CUBEVALUE("ThisWorkbookDataModel","[Measures].[Ticket sales]")');
      set(9,2,'=CUBEVALUE("ThisWorkbookDataModel","[Measures].[Margin]")');
    });
    const original=[valueAt(9,1),valueAt(9,2)];
    switchTo(2);writeCells(()=>set(1,1,'39'));switchTo(0);
    const changed=[valueAt(9,1),valueAt(4,2),valueAt(2,2)];
    switchTo(1);writeCells(()=>set(2,1,'15'));switchTo(0);
    return [...original,...changed,valueAt(1,6),valueAt(9,1),valueAt(4,2),valueAt(1,18)];
  });
  assert.deepEqual(measure,['20760','14220','20940','20940','8224','181','20979','20979','26']);
  await run(source=>{const next=JSON.parse(source);delete next.dataModel;loadBook(next)},source);
  assert.deepEqual(await snapshot(),first);
  await openFile('Reopened.xlsx',bytes);
  await p.waitForFunction(()=>book.name==='Reopened');
  assert.deepEqual(await snapshot(),first);
  await menu('Data','Solver…');await solve(p,calc);
  if(process.argv.includes('--write')){
    const out=resolve(__dirname,'../examples'),release=resolve(__dirname,'../../release');
    for(const dir of [out,release])mkdirSync(dir,{recursive:true});
    writeFileSync(join(out,'Steeplechase.khartoum'),source+'\n');
    writeFileSync(join(out,'Steeplechase.xlsx'),bytes);
    const file=join(release,'Khartoum-Steeplechase.html');
    const data=await run(async source=>{
      loadBook(JSON.parse(source));
      return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
    },source);
    writeFileSync(file,Buffer.from(data,'base64'));
    const tab=await browser.newPage({offline:true,viewport:{width:1320,height:884}});
    const errors=[];
    tab.on('pageerror',e=>errors.push(e.message));
    tab.on('request',req=>{if(/^https?:/i.test(req.url()))errors.push('Unexpected network request')});
    await tab.goto(pathToFileURL(file).href,{timeout:60000});
    await tab.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
    await tab.click('#cell-B8');
    if(process.env.SHOTS)await tab.screenshot({path:'/tmp/kh-steeplechase.png'});
    await tab.setViewportSize({width:390,height:844});
    await tab.getByRole('button',{name:'Data',exact:true}).click();
    await tab.getByText('Solver…',{exact:true}).click();
    await solve(tab,calc);
    await tab.close();assert.deepEqual(errors,[]);
  }
});
