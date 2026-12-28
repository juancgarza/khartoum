// Test the user-facing command, the JSON, both workbook formats and the
// self-contained HTML, including the privacy limits on workbook details.
'use strict';
const path=require('node:path'),fs=require('node:fs'),os=require('node:os');
const {spawnSync}=require('node:child_process');
const assert=require('node:assert/strict');
const {pathToFileURL}=require('node:url');
const Excel=require('exceljs');
const {chromium}=require('playwright-core');
const {unzipSync,unzlibSync}=require('fflate');
const {classify}=require('./audit-files.cjs');

const dir=fs.mkdtempSync(path.join(os.tmpdir(),'Khartoum batch '));
const out=path.join(dir,'File results');
const marker='VioletQuarry9257';
const testFile=(name,bytes)=>{
  const file=path.join(dir,name);
  fs.writeFileSync(file,bytes);
  return file;
};
const file=name=>path.join(out,'Checks.'+name);
function command(args,code){
  const res=spawnSync(process.execPath,[path.join(__dirname,'audit-files.cjs'),...args],{
    cwd:dir,encoding:'utf8',timeout:240000
  });
  if(res.error)throw res.error;
  assert(!res.stderr.includes(marker)&&!res.stdout.includes(marker));
  assert.equal(res.status,code,res.stderr);
  return res;
}
async function fixtures(){
  const input=new Excel.Workbook(),sales=input.addWorksheet(marker),hidden=input.addWorksheet('Extra',{state:'hidden'});
  input.properties.date1904=true;
  sales.getCell('A1').value=3;
  sales.getCell('A2').value={formula:'A1*7',result:19};
  sales.getCell('A3').value={formula:'"'+marker+' "',result:marker};
  sales.getCell('A4').value={formula:'1/0',result:{error:'#DIV/0!'}};
  sales.getCell('A5').value={formula:'A1+1'};
  hidden.getCell('A1').value={formula:'"'+marker+'"',result:'hidden-'+marker};
  const linked=new Excel.Workbook();
  linked.addWorksheet('Seat').getCell('A1').value={formula:"'[1]Seats'!B1+1",result:18};
  const values=new Excel.Workbook();
  values.addWorksheet('Prices').addRow([marker,16,17]);
  const tooBig=testFile('Large.xlsx','');fs.truncateSync(tooBig,64*1024*1024+1);
  return [
    testFile(marker+'.XLSX',await input.xlsx.writeBuffer()),
    testFile('Bad.xlsx',Buffer.from('broken '+marker)),
    testFile('Values.xltx',await values.xlsx.writeBuffer()),
    path.join(__dirname,'../examples/Weekend.xlsx'),
    testFile('Linked.xlsm',await linked.xlsx.writeBuffer()),
    testFile('Unsupported.csv','1,2,3'),testFile('Empty.xlsx',''),tooBig,
    path.join(dir,marker+'-unavailable.xlsx')
  ];
}
async function checkSheets(report){
  const stored=await new Excel.Workbook().xlsx.readFile(file('xlsx'));
  assert.deepEqual(stored.worksheets.map(s=>s.name),['Summary','Files','Inventory','Guide']);
  assert.equal(stored.getWorksheet('Summary').getCell('B4').result,report.files.length);
  assert.equal(stored.getWorksheet('Summary').getCell('B9').result,4);
  assert(stored.getWorksheet('Files').getTable('FileChecks'));
  const raw=fs.readFileSync(file('xlsx'));
  for(const part of Object.values(unzipSync(raw)))assert(!Buffer.from(part).includes(marker));
  for(const ext of ['khartoum','html','json'])assert(!fs.readFileSync(file(ext),'utf8').includes(marker));
  const data=fs.readFileSync(file('html'),'utf8').match(/<script id="kh-snapshot" [^>]+>([^<]+)<\/script>/);
  const unpacked=Buffer.from(unzlibSync(Buffer.from(data[1].split('.')[3],'base64'))).toString();
  assert(!unpacked.includes(marker));
  assert.deepEqual(JSON.parse(unpacked).sheets,JSON.parse(fs.readFileSync(file('khartoum'))).sheets);
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  try{
    const p=await browser.newPage({viewport:{width:1570,height:940},offline:true});
    const errors=[];
    p.on('request',r=>{if(/^https?:/i.test(r.url()))errors.push('Unexpected request')});
    p.on('pageerror',e=>errors.push(e.message));
    await p.goto(pathToFileURL(file('html')).href);
    await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded'&&$('toast').hidden);
    async function select(label,count,rate){
      await p.locator('#cell-B2 .dropdown').click();
      await p.locator('#menu').getByRole('button',{name:label,exact:true}).click();
      const result=await p.evaluate(()=>[valueAt(1,3),valueAt(1,12)]);
      assert.equal(+result[0],count);
      if(rate===null)assert.equal(result[1],'n/a');
      else assert(Math.abs(+result[1]-rate)<1e-11);
    }
    const shot=async name=>{
      if(process.env.SHOTS)await p.screenshot({path:path.join(os.tmpdir(),'kh-audit-'+name+'.png')});
    };
    await shot('start');
    await select('Review',2,1/5);
    await select('No formulas',1,null);
    await select('Failed',5,null);
    await select('Matched',1,1);
    await select('All files',9,17/21);
    for(let i=0;i<4;i++){
      if(i)await p.evaluate(i=>switchTo(i),i);
      await p.evaluate(()=>new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(done))));
      await shot('sheet'+i);
      const clipped=await p.locator('td[role=gridcell] > span:first-child').evaluateAll(cells=>
        cells.filter(el=>el.textContent&&el.clientWidth&&el.scrollWidth>el.clientWidth).map(el=>el.textContent));
      assert.deepEqual(clipped,[],'Clipped text on tab '+i+': '+clipped.join(' / '));
    }
    await p.setViewportSize({width:390,height:844});
    await p.evaluate(()=>switchTo(0));
    await select('Review',2,1/5);await shot('phone');
    assert(await p.evaluate(()=>$('cell-B13').getBoundingClientRect().right<=innerWidth));
    assert.deepEqual(errors,[]);
  }finally{await browser.close()}
}
async function main(){
  const files=await fixtures();
  assert.match(command(['--help'],0).stdout,/--strict/);
  assert.match(command([],1).stderr,/Usage/);
  assert.match(command(['--out',dir,files[0]],1).stderr,/new output directory/);
  const original=fs.readFileSync(files[0]);
  const r=command(['--strict','--out',out,...files],1);
  const report=JSON.parse(r.stdout),[a,b,c,d,e,f,g,h,j]=report.files;
  assert.deepEqual(report,JSON.parse(fs.readFileSync(file('json'))));
  assert.equal(report.files.length,9);
  assert.deepEqual([a.state,a.checked,a.matched,a.changes,a.missing,a.concealed,a.trailing,a.hidden,a.dateSystem],
    ['Review',4,1,3,1,1,1,1,1904]);
  assert.deepEqual([b.failed,f.failed,g.failed,h.failed,j.failed],
    ['Open failed','Unsupported type','Empty file','Over 64 MiB','Read failed']);
  assert.equal(c.state,'No formulas');assert.equal(d.state,'Matched');assert.equal(d.matched,16);
  assert.equal(e.state,'Review');assert(e.links&&e.warnings);
  assert.deepEqual(classify({held:1}),['Review','Pending results']);
  assert.deepEqual(classify({changes:0,exportChanges:1}),['Review','XLSX differences']);
  assert.deepEqual(fs.readFileSync(files[0]),original);
  await checkSheets(report);
  assert.equal(JSON.parse(command(['--strict',files[0]],2).stdout).files[0].changes,3);
  assert.equal(JSON.parse(command([files[0]],0).stdout).files[0].state,'Review');
  if(process.env.AUDIT_OUT)fs.copyFileSync(file('xlsx'),path.join(process.env.AUDIT_OUT,'AuditReview.xlsx'));
  console.log('Excel batch checks, changes, hidden inputs, skipped files, strict mode and count-only reports passed.');
}
main().catch(e=>{console.error(e);process.exitCode=1}).finally(()=>fs.rmSync(dir,{recursive:true,force:true}));
