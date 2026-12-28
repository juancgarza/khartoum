// Verify the public ZIP as an offline reader. Run against the staged bytes.
import {createHash} from 'node:crypto';
import {createRequire} from 'node:module';
import assert from 'node:assert/strict';
import {mkdtemp,readFile,rm,writeFile,mkdir} from 'node:fs/promises';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {tmpdir} from 'node:os';
import {join,dirname} from 'node:path';

const require=createRequire(new URL('../../khartoum/web/package.json',import.meta.url));
const {unzipSync}=require('fflate');
const sha=b=>createHash('sha256').update(b).digest('hex');
const base='Khartoum-Compatibility';
const name=base+'.zip';
function verifyManifest(bytes,files){
  const entries=bytes.toString('utf8').trimEnd().split('\n');
  assert.equal(entries.length,files.size);
  const rest=new Map(files);
  for(const line of entries){
    const [sum,item]=line.split('  ');
    assert(rest.has(item),item);
    assert.equal(sum,sha(rest.get(item)),item);
    rest.delete(item);
  }
  assert.equal(rest.size,0);
}
export async function verifyKit(browser,url,release){
  const download=await fetch(url+name);
  assert.equal(download.status,200);
  assert.equal(download.headers.get('content-type').split(';')[0],'application/zip');
  assert.equal(download.headers.get('content-disposition'),'attachment; filename="'+name+'"');
  const zip=Buffer.from(await download.arrayBuffer());
  const checksums=await fetch(url+'SHA256SUMS.txt');
  assert.equal(checksums.status,200);
  const file=key=>readFile(join(release,'compatibility',key));
  assert(zip.equals(await file(name)));
  const downloads=new Map([[name,zip]]);
  for(const ext of ['xlsx','khartoum'])downloads.set('Compatibility.'+ext,await file('Compatibility.'+ext));
  verifyManifest(await checksums.text(),downloads);
  const files=await exerciseKit(browser,zip,release);
  for(const report of ['grid','corpus','changes','recovery','parity','functions','structure']){
    const path=new URL('../../benchmarks/results/'+report+'.json',import.meta.url);
    assert(files.get('data/'+report+'.json').equals(await readFile(path)),report+' differs from the verified report');
  }
  console.log('Verified both manifests and all seven result files.');
}
export async function exerciseKit(browser,zip,release){
  const files=new Map();
  for(const [path,data] of Object.entries(unzipSync(zip))){
    assert(path.startsWith(base+'/'));
    const local=path.slice(base.length+1);
    assert(/^(?:(?:licenses|data)\/)?[\w.-]+$/.test(local)&&!local.includes('..'));
    files.set(local,Buffer.from(data));
  }
  const manifest=files.get('SHA256SUMS');
  files.delete('SHA256SUMS');
  verifyManifest(manifest,files);
  assert(files.get('Workbook.html').equals(await readFile(join(release,'scorecard/index.html'))));
  assert(files.get('CHANGELOG.md').equals(await readFile(join(release,'changelog/CHANGELOG.md'))));
  for(const ext of ['xlsx','khartoum']){
    const key='Compatibility.'+ext;
    assert(files.get(key).equals(await readFile(join(release,'compatibility',key))));
  }
  const path=await mkdtemp(join(tmpdir(),'Khartoum compatibility '));
  // Playwright's WebKit offline switch also disables file URLs.
  const page=await browser.newPage({offline:browser.browserType().name()!=='webkit',viewport:{width:1210,height:840}});
  await page.context().route(/^https?:/i,route=>route.abort());
  const issues=[];
  page.on('pageerror',e=>issues.push(e.message));
  page.on('request',req=>{if(/^https?:/.test(req.url()))issues.push(req.url().slice(0,80))});
  try{
    for(const [file,bytes] of files){
      const target=join(path,file);
      await mkdir(dirname(target),{recursive:true});
      await writeFile(target,bytes,{flag:'wx'});
    }
    await page.goto(pathToFileURL(join(path,'Report.html')).href);
    await page.locator('#rate span').waitFor();
    for(const [view,key] of Object.entries({formulas:'grid',workbooks:'corpus',pairs:'changes',investigate:'corpus',recovery:'recovery'})){
      await page.locator('#views a[href="#'+view+'"]').click();
      await page.locator('#views a[href="#'+view+'"][aria-current]').waitFor();
      const target=fileURLToPath(await page.locator('#receipt').evaluate(a=>a.href));
      assert.equal(target,join(path,'data',key+'.json'));
      assert(JSON.parse(await readFile(target,'utf8')).createdAt);
    }
    await page.locator('#views a[href="#formulas"]').click();
    for(const selector of ['#bundle','a[download]','.fn-actions a','.sheet','header nav a[href="CHANGELOG.md"]']){
      const urls=await page.locator(selector).evaluateAll(links=>links.map(a=>a.href));
      assert(urls.length>0);
      for(const url of urls)assert(files.has(fileURLToPath(url).slice(path.length+1)),url);
    }
    await page.locator('#book-panel summary').click();
    const summaries=[];
    for(const ext of ['xlsx','khartoum']){
      await page.locator('#book-file').setInputFiles(join(path,'Compatibility.'+ext));
      await page.waitForFunction(()=>document.querySelector('#book-results').textContent.includes('12 worksheets'));
      summaries.push(await page.locator('#book-results').textContent());
      assert.equal(await page.locator('#book-file').inputValue(),'');
      assert.match(await page.locator('#book-occurrences').textContent(),/In this file/);
      await page.locator('#book-clear').click();
      assert.equal(await page.locator('#book-results').textContent(),'');
    }
    assert.equal(summaries[0],summaries[1]);
    await page.locator('.fn-actions a').click();
    await page.waitForFunction(()=>window.khartoumReady,null,{timeout:60000});
    assert.equal(fileURLToPath(page.url()),join(path,'Workbook.html'));
    assert.equal(await page.evaluate(()=>current().name),'Lookup');
    assert.equal(await page.evaluate(()=>networkOff()),true);
    await page.locator('#cell-B2').click();
    await page.keyboard.type('RAND');
    await page.keyboard.press('Enter');
    await page.waitForFunction(()=>valueAt(0,2)==='All cases skipped');
    assert.deepEqual(issues,[]);
    console.log('Opened the report, results and editable sheet with networking disabled.');
    return files;
  }finally{
    await page.close();
    await rm(path,{recursive:true,force:true});
  }
}
