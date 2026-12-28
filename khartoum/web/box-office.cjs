'use strict';
const fs=require('node:fs'),{join,resolve}=require('node:path'),{pathToFileURL}=require('node:url');
const {spawnSync}=require('node:child_process');
// Exercise the price rules with an independent calculation in integer cents.
function allOrders(){
  const m=freshModel();let count=0;
  const cents=(tab,row,col)=>Math.round(100*Number(m.getCell(tab,row,col)?.text));
  for(let race=1;race<=3;race++)for(let stand=1;stand<=3;stand++){
    m.setUserInput(2,2,7,String(race));m.setUserInput(2,3,7,String(stand));
    const charge=Math.floor(([38,68,119][stand-1]*[100,110,125][race-1]+50)/100);
    for(let n=1;n<=12;n++)for(let extras=0;extras<8;extras++){
      m.setUserInput(0,9,2,String(n));
      for(let j=0;j<3;j++)m.setUserInput(0,j+12,2,(extras&(1<<j))?'TRUE':'FALSE');
      m.evaluate();
      const sum=charge*(n>=6?90:100)*n+((extras&1?6*n:0)+(extras&2?24*n:0)+(extras&4?18:0))*100;
      if([cents(0,2,2),cents(0,16,9),cents(2,7+stand,7)].some(value=>value!==sum))
        throw Error('Order mismatch at '+[race,stand,n,extras].join(', '));
      count++;
    }
  }
  return count;
}
require('./harness.cjs')('Box Office, 864 quotes, interactive controls, printable tickets and chart sheet',
async({p,browser,run,assert,go,press,openFile,exportFile})=>{
  await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  await run(()=>openBoxOffice());
  const initial=await run(()=>serializeBook()),file=await exportFile('Excel workbook (.xlsx)');
  const snapshot=()=>run(()=>[valueAt(1,1),valueAt(8,15),valueAt(3,1),valueAt(1,8),shapeText(current().shapes[0]),
    ...plotData(book.sheets[1],book.sheets[1].plots[0]).series[0].data.map(v=>Math.round(v*100))]);
  const first=['314','314','Autumn Cup','4','RAIL    /    4 GUESTS',19400,31400,51800];
  assert.deepEqual(await snapshot(),first);
  assert.match(await p.locator('#cell-F7').textContent(),/12:30 PM/);
  assert.equal(await run(allOrders),864);
  const spin=page=>page.getByRole('button',{name:'Increase Guests',exact:true});
  const total=page=>page.locator('#cell-B2');
  const event=page=>page.getByRole('combobox',{name:'Meeting',exact:true});
  await spin(p).click();
  assert.equal(await total(p).textContent(),'$388.00');
  await p.getByRole('slider',{name:'Party size'}).focus();await press('ArrowRight');
  assert.equal(await total(p).textContent(),'$421.20');
  await p.locator('#cell-B13 input').check();
  assert.equal(await total(p).textContent(),'$565.20');
  await p.getByRole('radio',{name:'Club',exact:true}).check();
  assert.equal(await total(p).textContent(),'$840.60');
  await event(p).selectOption({label:'Night Stakes'});
  assert.equal(await total(p).textContent(),'$1,002.60');
  assert.match(await p.locator('#cell-F7').textContent(),/6:00 PM/);
  await p.locator('#tabs .chart-tab').click();
  assert.equal(await run(()=>current().chartSheet),true);
  assert.deepEqual(await run(()=>plotData(current(),current().plots[0]).series[0].data.map(v=>Math.round(v*100))),
    [45720,65700,100260]);
  await p.locator('#tabs [data-sheet="0"]').click();
  await openFile('Ticket.xlsx',file);await p.waitForFunction(()=>book.name==='Ticket');
  assert.deepEqual(await snapshot(),first);assert.deepEqual(await run(()=>book.importWarnings||[]),[]);

  assert.equal(await run(allOrders),864);
  const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
  const out=spawnSync('pdftotext',['-layout','-','-'],{input:pdf});
  if(out.status===0){
    const pages=out.stdout.toString().split('\f').filter(t=>t.trim());
    assert.equal(pages.length,1);assert.match(pages[0],/KHARTOUM/);
    assert.match(pages[0],/Order total\s+\$314\.00/);
    assert.match(pages[0],/12:30 PM/);
    assert.doesNotMatch(pages[0],/Box Office|TOTAL DUE|Compare stands/i);
  }
  await spin(p).click();
  assert.equal(await total(p).textContent(),'$388.00');
  await p.getByRole('slider',{name:'Party size'}).focus();await press('ArrowRight');
  assert.equal(await total(p).textContent(),'$421.20');
  if(process.argv.includes('--write')){
    const examples=resolve(__dirname,'../examples'),release=resolve(__dirname,'../../release');
    for(const dir of [examples,release])fs.mkdirSync(dir,{recursive:true});
    fs.writeFileSync(join(examples,'Box-Office.khartoum'),initial+'\n');
    fs.writeFileSync(join(examples,'Box-Office.xlsx'),file);
    fs.writeFileSync(join(release,'Khartoum-Ticket.pdf'),pdf);
    const target=join(release,'Khartoum-Box-Office.html');
    const data=await run(async source=>{
      loadBook(JSON.parse(source));
      return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
    },initial);
    fs.writeFileSync(target,Buffer.from(data,'base64'));
    const tab=await browser.newPage({offline:true,viewport:{width:390,height:844}});
    const errors=[];
    tab.on('pageerror',e=>errors.push(e.message));
    tab.on('request',r=>{if(/^https?:/i.test(r.url()))errors.push('Unexpected network request')});
    await tab.goto(pathToFileURL(target).href,{timeout:60000});
    await tab.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
    assert.equal(await total(tab).textContent(),'$314.00');
    await spin(tab).click();
    assert.equal(await total(tab).textContent(),'$388.00');
    await tab.locator('#tabs .chart-tab').click();
    assert.deepEqual(await tab.evaluate(()=>plotData(current(),current().plots[0]).series[0].data.map(v=>Math.round(v*100))),
      [23800,38800,64300]);
    await tab.close();assert.deepEqual(errors,[]);
  }
});
