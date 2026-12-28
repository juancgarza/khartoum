'use strict';
const fs=require('node:fs');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Excel page pictures, header variants, shared media and PDF',async({p,run,go,press,assert,click,exportFile,openFile})=>{
  const ui=p.getByRole('dialog',{name:'Page setup'}),pic=p.getByRole('dialog',{name:'Header and footer pictures'});
  const btn=(node,label)=>node.getByRole('button',{name:label,exact:true}).click();
  const field=name=>ui.getByLabel(name,{exact:true}),input=name=>pic.getByLabel(name,{exact:true});
  const file=Buffer.from(await run(()=>{
    const s=sheet('Spring',seq(12).map(i=>['Team '+(i+1),String((i+1)*3)]));
    s.print={fit:'actual',titles:true};s.page={rowBreaks:[4,8]};
    s.notes={A1:'Shared media should coexist with notes.'};
    loadBook({name:'Team report',index:0,sheets:[s]});
    const c=document.createElement('canvas');c.width=240;c.height=60;
    const g=c.getContext('2d');g.fillStyle='#7e082b';g.fillRect(0,0,240,60);
    g.fillStyle='#fff3e1';g.font='bold 24px sans-serif';g.fillText('KHARTOUM',49,39);
    g.fillStyle='#fa415f';g.fillRect(16,17,20,25);
    return c.toDataURL().split(',')[1];
  }),'base64');
  async function settings(){
    await p.click('#file');await click('Page setup…');await btn(ui,'Headers & footers');
  }
  async function place(where,label){
    await btn(ui,'Picture…');
    await input('Picture position').selectOption(where);
    await input('Header or footer picture').setInputFiles({name:'Club.png',mimeType:'image/png',buffer:file});
    await pic.locator('.picture-preview img').waitFor();
    await input('Printed width').fill('120');assert.equal(+await input('Printed height').inputValue(),30);
    await input('Picture description').fill(label);
    if(process.env.SHOTS&&where==='LH')await p.screenshot({path:'/tmp/kh-page-image.png'});
    await btn(pic,'Use picture');await pic.waitFor({state:'detached'});
  }
  await settings();await place('CH','Draft');await btn(ui,'Cancel');
  assert.equal(await run(()=>book.media?.length||0),0);
  await settings();await field('Different first page').check();await field('Odd and even pages').check();
  await field('Page header').fill('&ROdd &&G &P');
  await place('CH','Club & "race"');assert.equal(await ui.locator('.page-picture').count(),1);
  await field('Edit header and footer').selectOption('first');await place('LH','Start');
  await field('Edit header and footer').selectOption('even');await place('RF','End');
  await btn(ui,'Layout');await field('top margin').fill('.85');await field('bottom margin').fill('.85');
  await btn(ui,'Apply');await ui.waitFor({state:'detached'});
  const check=()=>run(()=>{
    const plan=printPlan('sheet',printPreferences(current()));
    return [book.media.length,plan.pages.map((_,i)=>{
      const img=renderPaper(plan,i).querySelector('.page-picture');return [img?.alt,img?.style.height];
    })];
  });
  const expected=[1,[['Start','30px'],['End','30px'],['Club & "race"','30px']]];
  assert.deepEqual(await check(),expected);
  const data=await exportFile('Excel workbook (.xlsx)');
  const files=unzipSync(data),sheet=strFromU8(files['xl/worksheets/sheet1.xml']);
  assert.match(sheet,/<legacyDrawing /);assert.match(sheet,/<legacyDrawingHF /);
  assert.equal(Object.keys(files).filter(n=>n.startsWith('xl/media/')).length,1);
  const shapes=strFromU8(files['xl/drawings/header1.vml']);
  for(const id of ['CH','LHFIRST','RFEVEN'])assert(shapes.includes('id="'+id+'"'));
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Page-Pictures.xlsx',data);
  await openFile('Messages.xlsx',data);await p.waitForFunction(()=>book.name==='Messages');
  assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
  assert.deepEqual(await check(),expected);
  await run(async()=>{
    preparePrint(printPlan('sheet',printPreferences(current())));
    await Promise.all(Array.from(document.querySelectorAll('#printout img'),n=>n.decode()));
  });
  const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
  if(process.env.SHOTS)fs.writeFileSync('/tmp/kh-page-image.pdf',pdf);
  assert.match(pdf.toString('latin1'),/\/Subtype\s*\/Image\b/);
  await p.waitForFunction(()=>!document.querySelector('#printout'));
  await settings();await btn(ui,'Picture…');await btn(pic,'Remove picture');await btn(ui,'Apply');
  assert.deepEqual(await run(()=>Object.keys(current().page.images).sort()),['LHFIRST','RFEVEN']);
  assert.equal(await run(()=>current().page.headers.oddHeader),'&ROdd &&G &P&C');
  await press('Control+z');assert.deepEqual(await check(),expected);
});
