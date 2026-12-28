// Khartoum adapter for GRID's published compatibility-v1 replay harness.
// Run from the pinned benchmark checkout. Only workbook bytes and addresses
// go into the production importer. The upstream worker handles comparison.
import {createRequire} from 'node:module';
import {readFileSync} from 'node:fs';
import {resolve,basename,extname} from 'node:path';
import {pathToFileURL,fileURLToPath} from 'node:url';
import {createHash} from 'node:crypto';
import {strict as assert} from 'node:assert';
const here=fileURLToPath(new URL('../../khartoum/',import.meta.url));
const browserRequire=createRequire(resolve(here,'web/package.json'));
const html=resolve(process.env.KH_TEST_HTML||resolve(here,'Khartoum.html'));
export async function startBrowser(app=html){
  const {chromium}=browserRequire('playwright-core');
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  try{
    const version=browser.version();
    if(process.env.KH_GRID_BROWSER && version!==process.env.KH_GRID_BROWSER)throw Error('Browser changed during replay.');
    if(process.env.KH_GRID_APP && digest(app)!==process.env.KH_GRID_APP)throw Error('App changed during replay.');
    const page=await browser.newPage({offline:true,locale:'en-US',timezoneId:'UTC'});
    const errors=[];
    page.on('pageerror',e=>errors.push(String(e)));
    page.on('request',r=>{if(/^https?:/i.test(r.url()))errors.push('Attempted network access')});
    await page.goto(pathToFileURL(app).href);
    await page.waitForFunction(()=>window.khartoumReady);
    return {browser,page,errors};
  }catch(e){await browser.close();throw e}
}
function calculateFile({name,bytes,cells}){
  const original=book,active=model,cache=values;
  try{
    const next=validateWorkbook(decodeBook(fromExcel(fromBase64(bytes),name)));
    // Request a full calculation, even in a manually calculated file.
    // No previous iteration, saved formula cache or UI history is a result.
    delete next.pendingResults;
    for(const tab of next.sheets)delete tab.iterationSeeds;
    book=next;values=[];
    const result=freshModel();
    const ids=new Map(next.sheets.map((s,i)=>[s.name,i]));
    return cells.map(([tab,address])=>{
      const i=ids.get(tab);
      if(i==null)throw Error('Case worksheet absent from workbook.');
      const [x,y]=position(address),c=result.getCell(i,y+1,x+1);
      const [w,h]=c?.array?.DynamicAnchor||c?.array?.ArrayAnchor||[1,1];
      const area=w>1||h>1?address+':'+ref(x+w-1,y+h-1):address;
      const value=!c?.type?null:c.type===1?Number(c.text):c.type===4?c.text==='TRUE':c.text;
      return [value,area];
    });
  }finally{book=original;model=active;values=cache}
}
const key=c=>c.sheet+'\x00'+c.ref;
export async function readFile({page,errors},fixture,cases){
  const cells=cases.map(c=>[c.sheet,c.ref]);
  const pairs=await page.evaluate(calculateFile,{name:basename(fixture,extname(fixture)),bytes:readFileSync(fixture).toString('base64'),cells});
  if(errors.length)throw Error(errors.join(', '));
  const answers=new Map(pairs.map((pair,i)=>[key(cases[i]),pair]));
  const read=c=>answers.get(key(c))?.[0];
  read.spillRange=c=>answers.get(key(c))?.[1];
  return read;
}
const digest=(app=html)=>createHash('sha256').update(readFileSync(app)).digest('hex');
export const engine={
  name:'khartoum',get version(){return digest().slice(0,12)},
  get options(){return {appSha256:digest(),chromium:process.env.KH_GRID_BROWSER,locale:'en-US',timeZone:'UTC',recalculate:true}},
  warmUp:false,inProcess:false,noTimings:true,
  async buildFile(fixture,cases){
    const b=await startBrowser();
    try{return await readFile(b,fixture,cases)}
    finally{await b.browser.close()}
  }
};
export async function canary(){
  const target={sheet:'Sheet1',ref:'A3'};
  const file=resolve('replay/recalc-canary.xlsx');
  process.env.KH_GRID_APP=digest();
  const b=await startBrowser();
  try{
    process.env.KH_GRID_BROWSER=b.browser.version();
    const value=await readFile(b,file,[target]);
    assert.equal(value(target),3,'The cached value must be ignored.');
    assert.equal(value.spillRange(target),'A3');
  }finally{await b.browser.close()}
  console.log('Poisoned workbook recalculated to 3.');
}
if(import.meta.main){
  await canary();
  if(!process.argv.includes('--verify-recalc')){
    const {replay}=await import(pathToFileURL(resolve('replay/common.ts')).href);
    await replay(engine,import.meta.url);
  }
}
