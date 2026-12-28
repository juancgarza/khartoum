// An optional full replay of the file picker against the independent XML
// counts in corpus.py. The offline report never receives the expected counts.
'use strict';
const assert=require('node:assert/strict');
const {readFileSync}=require('node:fs');
const {createHash}=require('node:crypto');
const {join,resolve}=require('node:path');
const {pathToFileURL}=require('node:url');
const web=require('node:module').createRequire(resolve(__dirname,'../../../khartoum/web/package.json'));
const {chromium}=web('playwright-core');
const {output}=require('./build.cjs');
const root=resolve(process.env.KH_CORPUS||join(__dirname,'../../.out/corpus'));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');

async function scan({bytes,macro}){
  const file=new File([Uint8Array.from(atob(bytes),ch=>ch.charCodeAt(0))],macro?'book.xlsm':'book.xlsx');
  const index=new Set(reportData.formulas.index.items.map(row=>row.name));
  const result=await worksheetFiles.inventory(file,index);
  if(result.error)return {error:result.error};
  const {sheets,hidden,formulas,empty,shared,withCalls,unknown}=result;
  return {sheets,hidden,formulas,empty,shared,withCalls,filesWithUnlistedNames:Number(unknown>0)};
}

async function main(){
  const index=readFileSync(join(root,'index.json'));
  assert.equal(sha(index),require('../../results/corpus.json').indexSha256,'Expected the pinned corpus.py index.');
  const {files}=JSON.parse(index);
  const digest=sha(readFileSync(output));
  const totals={sheets:0,hidden:0,formulas:0,empty:0,shared:0,withCalls:0,filesWithUnlistedNames:0};
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  let page,errors=0;
  try{
    for(const [i,item] of files.entries()){
      if(i%200===0){
        await page?.close();
        page=await browser.newPage({offline:true});
        page.on('pageerror',()=>errors++);
        await page.route(/^https?:/,route=>{errors++;return route.abort()});
        await page.goto(pathToFileURL(output).href,{timeout:120000});
      }
      const bytes=readFileSync(join(root,'files',item.key+'.bin'));
      assert.equal(sha(bytes),item.key);
      const counts=await page.evaluate(scan,{bytes:bytes.toString('base64'),macro:item.macro});
      const label='Workbook '+(i+1);
      assert.equal(errors,0,label+' attempted network access or encountered a page error');
      assert.equal(counts.error,undefined,label+' failed to scan');
      assert.equal(counts.sheets,item.tabs,label+' sheet count');
      assert.equal(counts.formulas+counts.shared+counts.empty,item.references+item.volatile+item.missing,
        label+' formula tag count');
      for(const key of Object.keys(totals))totals[key]+=counts[key];
      if((i+1)%250===0)console.log(i+1,'of',files.length,'files checked');
    }
    assert.equal(sha(readFileSync(output)),digest,'Report changed during replay.');
    console.log('Matched sheet and formula tag counts in',files.length,'files.',totals);
  }finally{await browser.close()}
}
main().catch(error=>{console.error(error);process.exitCode=1});
