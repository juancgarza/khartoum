// Untimed checks for entire strata excluded from the cross-engine comparison.
// Use the shipped browser importer and remove formula caches in memory. Only
// aggregate counts and fixture IDs may go in the public results.
'use strict';
const {chromium}=require('../../khartoum/web/node_modules/playwright-core');
const {pathToFileURL}=require('node:url');
const {createHash}=require('node:crypto');
const {root,manifest,fs,path,runtime,write,assert,same}=require('./common.cjs');
const app=path.resolve(__dirname,'../../khartoum/Khartoum.html');
const sha=b=>createHash('sha256').update(b).digest('hex');
const {cohorts,other,totals}=require('./cohorts.cjs');
function observe({b64,debug,language,dateOrder,snapshots}){
  const files=unpackWorkbook(fromBase64(b64));
  const wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml');
  const targets=[],spills=[];
  for(const [i,sheet] of descendants(wb,'sheet').entries()){
    const path=rels.get(sheet.getAttributeNS(nsRel,'id')).target;
    const xml=xmlPart(files,path),cells=descendants(xml,'c');
    const children=[];
    for(const c of cells){
      const f=child(c,'f');
      if(!f)continue;
      const id=attr(c,'r'),[x,y]=rangeOf(id);
      const v=child(c,'v'),type=attr(c,'t');
      // Match prepare.py. An empty string is a result when t="str".
      // A missing value or empty numeric cache supplies no comparison.
      const text=v?.textContent;
      const value=!v?null:type==='str'?text:!text?null:type==='b'?/^(true|1)$/i.test(text):
        type==='e'?{error:text}:(!type||type==='n')&&Number.isFinite(+text)?Number(text):null;
      targets.push({i,id,x,y,value});
      c.removeAttribute('t');
      v?.remove();
      if(attr(f,'t')==='array'&&attr(f,'ref').includes(':')){
        const p=rangeOf(attr(f,'ref'));
        children.push(p);
        spills.push([i,x,y,p[2]-p[0]+1,p[3]-p[1]+1]);
      }
    }
    if(children.length)for(const c of cells){
      const [x,y]=rangeOf(attr(c,'r'));
      if(!child(c,'f')&&children.some(p=>inRect(x,y,p)&&(x!==p[0]||y!==p[1])))c.remove();
    }
    savePart(files,path,xml);
  }
  const source=fromExcel(Codec.zipSync(files,{level:1}),'Recalculation');
  source.calendarLanguage=language;
  source.dateOrder=dateOrder;
  loadBook(source);
  let reconnected=0;
  if(snapshots)for(const group of workbookLinkGroups()){
    const saved=savedLinkSource(group);
    if(saved){reconnectWorkbookLink(group,snapshotChoice,saved);reconnected++}
  }
  if(!(model instanceof BloodWorkbook)||book.name!=='Recalculation')throw Error('Failed import');
  const checks=targets.map(({i,id,x,y,value})=>{
    const v=model.getCell(i,y+1,x+1),formula=model.getCellContent(i,y+1,x+1);
    const actual=!v?null:v.type===16?{error:v.text}:v.type===1?+v.text:v.type===4?v.text==='TRUE':v.text;
    return {value,actual,live:formula.startsWith('='),...(debug?{i,id,formula}:{})};
  });
  const shape=spills.filter(([i,x,y,w,h])=>{
    const array=model.getCellArrayStructure(i,y+1,x+1)?.DynamicAnchor;
    return array?.[0]===w&&array?.[1]===h;
  }).length;
  return {checks,shape,spills:spills.length,reconnected};
}

async function run(){
  const debug=process.argv.includes('--diagnose');
  const language=process.argv.find(s=>s.startsWith('--calendar='))?.slice(11)||'en';
  assert(['en','es','de','fr','pt','it'].includes(language));
  const dateOrder=process.argv.includes('--day-first')?'DMY':'MDY';
  const snapshots=process.argv.includes('--saved-links');
  const all=process.argv.includes('--all');
  const extra=process.argv.includes('--additional')||snapshots;
  const label=all?'all-formulas':extra?'additional':'extended';
  const groups=all?['screened',...cohorts,...other]:extra?other:cohorts;
  const population=manifest.items.filter(row=>groups.includes(row.excluded??'screened'));
  const filter=process.argv.slice(2).filter(x=>/^[0-9]+(?:-[0-9]+)?$/.test(x));
  const selected=filter.length?population.filter(s=>filter.includes(s.id)):population;
  assert.equal(population.length,all?292:extra?31:135);
  assert(selected.length);
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  const cases=[],issues={},requests=[],errors=[],appSha256=sha(fs.readFileSync(app));
  try{
    let page;
    for(const [index,{id,sha256,excluded,formulas,cached}] of selected.entries()){
      if(index%12===0){
        await page?.close();
        page=await browser.newPage({offline:true,viewport:{width:1100,height:740}});
        page.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push('network')});
        page.on('pageerror',e=>errors.push(e.name));
        await page.goto(pathToFileURL(app).href);
        await page.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
      }
      const file=fs.readFileSync(path.join(root,'xlsx',id+'.xlsx'));
      assert.equal(sha(file),sha256,id);
      const {checks,shape,spills,reconnected}=await page.evaluate(observe,{b64:file.toString('base64'),debug,language,dateOrder,snapshots});
      assert.equal(checks.length,formulas,id);
      assert.equal(checks.filter(c=>c.value!==null).length,cached,id);
      const bad=checks.filter(c=>c.value!==null&&!same(c.actual,c.value));
      const live=checks.filter(c=>c.live).length;
      if(debug&&bad.length)issues[id]=bad;
      if((bad.length||shape!==spills||live!==formulas||cached!==formulas||reconnected)&&process.argv.includes('--verbose')){
        console.log(id,excluded,cached-bad.length+'/'+cached,'live='+live+'/'+formulas,'spills='+shape+'/'+spills,'reconnected='+reconnected);
      }
      cases.push({id,cohort:excluded??'screened',formulas,cached,live,matched:cached-bad.length,spills,shape,reconnected});
    }
    assert.deepEqual(errors,[]);
    assert.deepEqual(requests,[]);
    assert.equal(appSha256,sha(fs.readFileSync(app)),'App changed during test');
    const tag=(snapshots?'-saved-links':'')+((dateOrder==='MDY'&&language==='en')?'':'-'+dateOrder+'-'+language);
    if(debug)write(label+'-local'+tag,issues);
    const summary=totals(cases);
    const strata=Object.fromEntries(groups.map(k=>[k,totals(cases.filter(c=>c.cohort===k))]));
    const receipt={dateOrder,language,snapshots,sha256:manifest.sha256,wasmSha256:runtime.sha256,appSha256,
      chromium:browser.version(),summary,strata,cases};
    console.log(JSON.stringify({summary,strata},null,2));
    if(!filter.length)write(label+tag,receipt);
  }finally{await browser.close()}
}
if(require.main===module)run().catch(e=>{console.error(e);process.exitCode=1});
module.exports={cohorts,other,totals};
