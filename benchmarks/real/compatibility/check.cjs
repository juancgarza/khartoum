// Exercise the single-file report without any web access.
'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const {pathToFileURL}=require('node:url');
const {createRequire}=require('node:module');
const web=createRequire(path.resolve(__dirname,'../../../khartoum/web/package.json'));
const browsers=web('playwright-core');
const {render,output}=require('./build.cjs');
const paths={chromium:process.env.CHROME,firefox:process.env.FIREFOX,webkit:process.env.WEBKIT};
const n=v=>v.toLocaleString('en-US');
const pair=(a,b)=>n(a)+' of '+n(b);
const id=label=>label.toLowerCase().replace(/[^a-z0-9]+/g,'-');
function cases(data){
  const {formulas:g,archive:w,pairs:p,investigation:t,fixes:[f]}=data;
  const starts=t.complete+t.limited;
  const leads=t.leads.reduce((s,r)=>s+(r.label==='No lead'?0:r.books),0);
  return [
    ['formulas','grid',8,8,[g.total.pass,g.total.counted],[g.total.pass,g.total.counted]],
    ['workbooks','corpus',4,4,[w.total.matched,w.total.checked],[w.total.allMatched,w.total.withAnswers]],
    ['pairs','changes',3,3,[p.total.verified,p.total.pairs],[p.total.bothChanged,p.total.changed]],
    ['investigate','corpus',8,4,[leads,starts],[t.complete,t.files]],
    ['recovery','recovery',3,3,[f.exact,f.books],[f.silentExact,f.silent]]
  ];
}
async function testFinder(page,name,here,g,width){
  const get=s=>page.locator(s);
  await page.goto(here+'#formulas');
  await get('#jump').click();
  const search=get('#function');
  assert(await search.evaluate(el=>document.activeElement===el));
  const {items,rest}=g.index;
  const has=key=>items.find(r=>r.name===key);
  const selected=async key=>{
    assert.equal(await get('#function-name').textContent(),key);
    assert.equal(await get('#matches [aria-pressed=true]').textContent(),key);
    const r=has(key);
    assert.deepEqual(await get('#function-counts dd').allTextContents(),[r.cases,r.skip,r.counted-r.pass].map(n));
    const answer=await get('#function-match').textContent();
    if(r.counted)assert(answer.startsWith(pair(r.pass,r.counted)+' scored cases'));
    else{
      assert(!answer.includes('%'));
      assert(answer.includes(r.cases?'No scored cases':'No GRID case'));
    }
    assert.deepEqual(await get('#reasons p span').allTextContents(),[
      ...r.log.map(([label])=>label),...r.unsupported?['Unsupported']:[],...r.error?['Calculation failed']:[]
    ]);
  };
  await selected('XLOOKUP');
  assert((await get('#weight').textContent()).includes(pair(has('ROMAN').counted+has('ARABIC').counted,g.total.counted)));
  for(const [text,expected] of [['=xlookup(A2,B:B,C:C)','XLOOKUP'],['=@_xlfn.XLOOKUP(A2,B:B,C:C)','XLOOKUP'],
    ['=_xlfn._xlws.FILTER(A1:A4,B1:B4)','FILTER'],['=_xlfn.FORECAST.ETS.SEASONALITY(','FORECAST.ETS.SEASONALITY']]){
    await search.fill(text);
    await selected(expected);
    assert.equal(new URL(page.url()).hash,'#formulas');
  }
  await search.press('Escape');
  await get('#paste-demo').click();
  assert.deepEqual(await get('#matches button').allTextContents(),['IFERROR','SORT','FILTER']);
  assert(!await get('#paste-demo').isVisible());
  assert.equal(await get('#matches button').nth(1).getAttribute('data-score'),n(has('SORT').pass)+'/'+n(has('SORT').counted));
  assert.equal(await get('#matches button').nth(1).getAttribute('data-gap'),'');
  const listed=items.filter(r=>r.status!=='Unlisted');
  assert((await get('#breadth').textContent()).includes(n(listed.length)+' names'));
  const paste='=IFERROR(_xlfn.XLOOKUP(Orders!C11,Sales[SUM(3)],F:F),BESSELI(RAND(),0))+MYRATE(8500,"=MIN(1)")';
  const callerNames=get('#matches button');
  await search.fill(paste);
  assert.deepEqual(await callerNames.allTextContents(),['IFERROR','XLOOKUP','BESSELI','RAND']);
  assert.match(await get('#call-summary').textContent(),/^5 distinct names.*1 outside the index/);
  assert.equal(await get('#call-summary bdi').textContent(),'MYRATE');
  assert.equal(await callerNames.last().getAttribute('data-score'),'Unscored');
  await get('#coverage').selectOption({index:3});
  assert.deepEqual(await callerNames.allTextContents(),['RAND']);
  await get('#coverage').selectOption({index:0});
  await get('#matches button').nth(1).click();
  await page.waitForFunction(()=>document.title.startsWith('XLOOKUP ·'));
  await selected('XLOOKUP');
  assert.equal(await search.inputValue(),paste);
  assert.equal(new URL(page.url()).hash,'#formulas/function/XLOOKUP');
  await get('#function-copy').click();
  assert.equal(await page.evaluate(()=>window.shared),'https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/XLOOKUP');
  for(const size of [320,805,1280])await width(size,'paste');
  await search.fill('=SUM(1)+XLOOKUP()+VLOOKUP()+BESSELI()+RAND()+JOIN()+ROUND()+FILTER()');
  await get('#next').click();
  assert.deepEqual(await callerNames.allTextContents(),['ROUND','FILTER']);
  await search.fill('=A1*(B1+C1)');
  assert.match(await get('#call-summary').textContent(),/No function names/);
  await search.fill('=SUM('+'1+'.repeat(4100)+'1)');
  assert.equal(await callerNames.count(),0);
  assert.match(await get('#call-summary').textContent(),/shorter/);
  await search.fill('  sum  ');
  assert.equal(await get('#call-summary').isVisible(),false);
  await selected('SUM');
  await search.press('ArrowDown');
  const names=get('#matches button');
  assert(await names.first().evaluate(b=>b===document.activeElement));
  await page.keyboard.press('ArrowRight');
  assert(await names.nth(1).evaluate(b=>b===document.activeElement));
  await page.keyboard.press('Escape');
  assert(await search.evaluate(el=>document.activeElement===el));
  await search.press('Escape');
  await selected('XLOOKUP');
  await get('#next').click();
  assert.equal(await get('#previous').isDisabled(),false);
  await get('#previous').click();
  await selected('XLOOKUP');
  const coverage=get('#coverage');
  await coverage.selectOption({index:1});
  assert.equal(await get('#function-name').textContent(),items.filter(r=>r.counted>r.pass).sort((a,b)=>b.counted-b.pass-a.counted+a.pass)[0].name);
  await coverage.selectOption({index:3});
  await search.fill('JOIN');
  await selected('JOIN');
  assert.equal(await get('#registry').textContent(),'Blood + helper');
  await search.fill('RAND');
  await selected('RAND');
  await coverage.selectOption({index:0});
  for(const key of ['ADD','ECMA.CEILING','FORECAST.ETS.SEASONALITY','BESSELI']){
    await search.fill(key.toLowerCase());
    await selected(key);
    for(const size of [320,390,805,1024,1440])await width(size,'lookup '+key);
  }
  await search.press('Enter');
  const hash='#formulas/function/BESSELI';
  await page.waitForFunction(hash=>location.hash===hash&&document.title.includes('BESSELI'),hash);
  assert.equal(await get('#chart [aria-pressed=true]').count(),0);
  await get('#function-copy').click();
  const link='https://khartoum.jcgarzar.workers.dev/compatibility/'+hash;
  assert.equal(await page.evaluate(()=>window.shared),link);
  await page.evaluate(()=>{window.denyCopy=true});
  await get('#function-copy').click();
  assert.equal(await get('#function-status input').inputValue(),link);
  await page.reload();
  await get('#function-result').waitFor();
  assert.equal(await search.inputValue(),'BESSELI');
  await selected('BESSELI');
  for(const query of ['*','__proto__','<em>foreign</em>']){
    await search.fill(query);
    assert.equal(await names.count(),0);
    assert.equal(await get('#function-name').textContent(),'No match');
    assert.equal(await get('#function-copy').isVisible(),false);
    assert.equal(await get('#function-result em').count(),0);
  }
  await page.goto(here+'#formulas/function/__proto__');
  await page.waitForFunction(()=>document.getElementById('function-name').textContent==='XLOOKUP');
  await selected('XLOOKUP');
  if(name==='chromium'){
    const download=page.waitForEvent('download');
    await get('#function-csv').click();
    const file=await download;
    assert.match(file.suggestedFilename(),/^Khartoum-functions-\d{4}-\d\d-\d\d\.csv$/);
    const rows=fs.readFileSync(await file.path(),'utf8').trim().split('\r\n').slice(1);
    assert.deepEqual(rows,[...items,...rest].map(r=>['"'+r.name+'"','"'+(r.status||'Group')+'"',
      r.cases,r.skip,r.counted,r.pass,r.counted-r.pass,r.multiple].join(',')));
  }
}
async function testLocalFile(page,name,here,g,width){
  const get=selector=>page.locator(selector);
  await page.goto(here+'#formulas/find');
  await page.waitForFunction(()=>document.activeElement.id==='function');
  await page.goto(here+'#formulas/file');
  await page.waitForFunction(()=>document.activeElement.id==='book-choose');
  assert.equal(await get('#book-panel').evaluate(el=>el.open),true);
  assert.equal(await get('#book-results').textContent(),'');
  const search=get('#function'),fileInput=get('#book-file');
  const visible=()=>get('#matches button').allTextContents();
  const file=(suffix,s)=>({name:'Private-budgets.'+suffix,mimeType:'application/octet-stream',buffer:Buffer.from(s)});
  const load=async(input,expected)=>{
    await fileInput.setInputFiles(input);
    await page.waitForFunction(s=>document.getElementById('book-results').textContent.includes(s),expected);
    assert.equal(await fileInput.inputValue(),'');
  };
  const native=rows=>file('khartoum',JSON.stringify({version:2,name:'Private-budgets',sheets:[{rows}]}));
  const probe=native([['=SUM(B2)+SUM(B3)','=SUM(SORT(A1:A9))','=RAND()','=PrivateFee("abc")'],null,
    ['=1+1',"'=SUM(B1)",'="PrivateFee("','=BESSELI(C4,1)']]);
  await load(probe,'7 formula definitions');
  const text=await get('#book-results').textContent();
  assert.match(text,/5 with function calls.*4 indexed names.*2 with differences.*1 without scores.*1 other name outside/);
  assert.equal(await get('#function-name').textContent(),'SUM');
  assert.equal(await get('#book-occurrences').textContent(),'In this file · 2 formula definitions');
  assert.deepEqual(await visible(),['SUM','BESSELI','RAND','SORT']);
  assert.doesNotMatch(await get('body').innerText(),/PrivateFee|Private-budgets/i);
  await get('#coverage').selectOption({index:1});
  assert.deepEqual(await visible(),['BESSELI','SORT']);
  await get('#coverage').selectOption({index:3});
  assert.deepEqual(await visible(),['RAND']);
  await get('#coverage').selectOption({index:0});
  await search.fill('BESS');
  await search.press('Enter');
  await page.waitForFunction(()=>document.title.startsWith('BESSELI ·'));
  assert.equal(await get('#book-occurrences').textContent(),'In this file · 1 formula definition');
  assert.equal(new URL(page.url()).hash,'#formulas/function/BESSELI');
  await page.evaluate(()=>{window.denyCopy=false});
  await get('#function-copy').click();
  assert.equal(await page.evaluate(()=>window.shared),'https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/BESSELI');
  await search.press('Escape');
  assert.equal((await visible()).length,4);
  for(const size of [320,390,805,1280])await width(size,'local workbook');
  if(name==='chromium'){
    const problems=await page.evaluate(async()=>{
      const {violations}=await window.axe.run({runOnly:{type:'tag',values:['wcag2a','wcag2aa','wcag21a','wcag21aa','best-practice']}});
      return violations.map(v=>[v.id,v.nodes.map(node=>node.target)]);
    });
    assert.deepEqual(problems,[]);
    const save=page.waitForEvent('download');
    await get('#function-csv').click();
    const output=await save;
    assert.match(output.suggestedFilename(),/^Khartoum-file-functions-\d{4}-\d\d-\d\d\.csv$/);
    const records=fs.readFileSync(await output.path(),'utf8').trim().split('\r\n').slice(1);
    assert.deepEqual(records,['SUM','BESSELI','RAND','SORT'].map(k=>{
      const r=g.index.items.find(v=>v.name===k);
      return ['"'+k+'"',k==='SUM'?2:1,'"'+r.status+'"',r.counted,r.pass,r.counted-r.pass,r.skip].join(',');
    }));
  }
  await get('#book-clear').click();
  assert.equal(await get('#book-results').textContent(),'');
  assert.equal(await get('#book-occurrences').isVisible(),false);
  await load(native([['=1+1']]),'No function calls');
  assert.equal(await get('#function-csv').isVisible(),false);
  assert.deepEqual(await visible(),[]);
  await load(file('xlsx','Not a workbook'),'Could not read');
  assert.equal(await get('#book-clear').isVisible(),false);
  assert.equal(await get('#function-csv').isVisible(),true);
  for(const ext of ['xlsx','khartoum']){
    await load(path.resolve(__dirname,'../../../khartoum/examples/Intermission.'+ext),'16 formula definitions');
    assert((await get('#book-results').textContent()).includes('10 with function calls'));
    await search.fill('SUM');
    assert.equal(await get('#book-occurrences').textContent(),'In this file · 2 formula definitions');
    await get('#book-panel summary').click();
    await get('#book-occurrences').waitFor({state:'hidden'});
    assert.equal(await search.inputValue(),'');
    await get('#book-panel summary').click();
  }
  await load(probe,'4 indexed names');
  await page.goto(here+'#pairs');
  await page.waitForFunction(()=>document.getElementById('book-results').textContent==='');
  assert.equal(await get('#book-panel').evaluate(el=>el.open),false);
}
async function run(name,file,data){
  assert(Object.hasOwn(paths,name),name);
  const browser=await browsers[name].launch({executablePath:paths[name]});
  const errors=[],network=[];
  try{
    const page=await browser.newPage({offline:name!=='webkit',viewport:{width:1280,height:900}});
    const get=s=>page.locator(s);
    const here=pathToFileURL(file).href;
    await page.context().route(/^https?:/i,r=>{network.push(r.request().url().slice(0,72));return r.abort()});
    page.on('pageerror',e=>errors.push(e.message));
    await page.addInitScript(()=>{
      Object.defineProperty(navigator,'clipboard',{value:{
        writeText(url){
          if(window.denyCopy)throw Error('Unavailable');
          window.shared=url;
        }
      }});
    });
    if(name==='chromium')await page.addInitScript({path:web.resolve('axe-core/axe.min.js')});
    await page.goto(here,{timeout:60000});
    await page.waitForFunction(()=>document.fonts.status==='loaded'&&document.querySelector('#outcome strong'));
    const fonts=await page.evaluate(()=>Array.from(document.fonts,f=>f.status));
    assert.deepEqual(fonts,['loaded','loaded']);
    const width=async(size,context)=>{
      await page.setViewportSize({width:size,height:900});
      const problems=await page.evaluate(()=>{
        const overflow=Array.from(document.querySelectorAll('header, .views, .downloads, .reading, .actions, .bar, .mode, #outcome, .rate, #stats, #caption, .plot-head, #lookup, .finder, .answer, .fn-head, .fn-actions, #book-panel, #book-results, #call-summary, #matches, #function-counts, .browse, .pages, #link-review, .comparison, #source-bars, #source-scope'))
          .filter(e=>e.scrollWidth>e.clientWidth+2).map(e=>e.className||e.id||e.tagName);
        if(document.documentElement.scrollWidth>innerWidth+1)overflow.push('page');
        return overflow;
      });
      assert.deepEqual(problems,[],name+' '+size+' '+context+' overflowed '+problems.join(', '));
    };
    for(const selector of ['.sheet','.fn-actions a']){
      assert.equal(await get(selector).getAttribute('href'),'https://khartoum.jcgarzar.workers.dev/scorecard/');
    }
    for(const [view,receipt,count,other,expected,second] of cases(data)){
      await get('#views [href="#'+view+'"]').click();
      await get('#views [href="#'+view+'"][aria-current]').waitFor();
      assert.equal(await get('#outcome strong').textContent(),pair(...expected),view);
      assert.equal(await get('#chart button').count(),count);
      assert.equal(await get('#lookup').isVisible(),view==='formulas');
      assert.equal(await get('#jump').isVisible(),view==='formulas');
      assert.equal(await get('#link-review').isVisible(),view==='workbooks');
      if(view==='workbooks'){
        const {files,withInputs,withPreview,matches:c,gained,equal,fewer,lost,mixedGains,fullyMatched}=data.archive.sources;
        const effect=await get('#source-files').textContent();
        assert(effect.includes(n(gained)+' previews had more matches, '+n(equal)+' had the same count and '+n(fewer)+' had fewer.'));
        assert(effect.includes(n(mixedGains)+' lost at least one match.'));
        assert.equal(gained+equal+fewer,c.files);
        assert.equal(lost>=fewer+mixedGains,true);
        const bars=await get('#source-bars strong').allTextContents();
        assert.deepEqual(bars.map(s=>s.split(' · ')[0]),[c.before,c.after].map(n));
        const widths=await get('#source-bars .track span').evaluateAll(els=>els.map(el=>parseFloat(el.style.width)));
        [c.before,c.after].forEach((x,i)=>assert(Math.abs(widths[i]-(c.checked?x*100/c.checked:0))<.001));
        assert((await get('#source-scope').textContent()).includes(n(c.files)+' of those previews'));
        if(name==='chromium'){
          const download=page.waitForEvent('download');
          await get('#source-csv').click();
          const file=await download;
          assert.equal(file.suggestedFilename(),'Khartoum-link-previews-'+data.asOf+'.csv');
          const values=fs.readFileSync(await file.path(),'utf8').trim().split('\r\n')[1];
          assert.deepEqual(values.split(',').map(Number),[files,withInputs,withPreview,c.files,c.checked,c.before,
            c.after,c.improved,c.regressed,c.changedMismatches,c.savedErrorsToValues,
            gained,equal,fewer,lost,mixedGains,fullyMatched]);
        }
      }
      assert((await get('#receipt').getAttribute('href')).endsWith('/'+receipt+'.json'));
      assert.match(await get('#try').getAttribute('href'),/^https:\/\/khartoum\.jcgarzar\.workers\.dev\/\?try=\w+$/);
      assert(await get('table tbody tr').count()>=count);
      assert.equal(await get('#reset').isVisible(),false);
      for(const size of [320,390,805,1024,1440])await width(size,view);
      await get('#mode button').last().click();
      await page.waitForFunction(()=>document.querySelector('#mode button:last-child').getAttribute('aria-pressed')==='true');
      assert.equal(await get('#chart button').count(),other);
      assert.equal(await get('#outcome strong').textContent(),pair(...second));
      const bars=get('#chart button');
      await bars.first().focus();
      await page.keyboard.press('End');
      assert(await bars.last().evaluate(b=>b===document.activeElement));
      await page.keyboard.press('ArrowDown');
      assert(await bars.first().evaluate(b=>b===document.activeElement));
      await page.keyboard.press('Enter');
      await get('#chart [aria-pressed=true]').waitFor();
      assert.equal(await get('#eyebrow').textContent(),await bars.first().locator('span').first().textContent());
      await width(320,view+' selected');
      assert(await get('.row-detail').isVisible());
      await get('#reset').click();
      await get('#reset').waitFor({state:'hidden'});
      assert.equal(await get('#outcome strong').textContent(),pair(...second));
      await width(1280,view+' second');
      if(name==='chromium'){
        await get('#counts summary').click();
        const issues=await page.evaluate(async()=>{
          const tags=['wcag2a','wcag2aa','wcag21a','wcag21aa','best-practice'];
          const {violations}=await window.axe.run({runOnly:{type:'tag',values:tags}});
          return violations.map(({id,nodes})=>[id,nodes.map(node=>node.target)]);
        });
        assert.deepEqual(issues,[],view+' accessibility '+JSON.stringify(issues));
        const download=page.waitForEvent('download');
        await get('#csv').click();
        const item=await download;
        assert.equal(item.suggestedFilename(),'Khartoum-'+view+'-'+data.asOf+'.csv');
        const csv=fs.readFileSync(await item.path(),'utf8').trim();
        assert.equal(csv.split('\r\n').length,await get('table tr').count());
        assert(!/^"[-+=@]/m.test(csv));
        await get('#counts summary').click();
      }
    }
    await testFinder(page,name,here,data.formulas,width);
    await testLocalFile(page,name,here,data.formulas,width);
    const pick=data.formulas.items[0];
    const hash='#formulas/differences/'+id(pick.label);
    await page.goto(here+hash);
    await get('#chart [aria-pressed=true]').waitFor();
    assert.equal(await get('#outcome strong').textContent(),pair(pick.pass,pick.counted));
    const link='https://khartoum.jcgarzar.workers.dev/compatibility/'+hash;
    await get('#share').click();
    assert.equal(await page.evaluate(()=>window.shared),link);
    await page.evaluate(()=>{window.denyCopy=true});
    await get('#share').click();
    assert.equal(await get('#copied input').inputValue(),link);
    await page.reload();
    await get('#chart [aria-pressed=true]').waitFor();
    assert.equal(await get('#eyebrow').textContent(),pick.label);
    await page.goto(here+'#__proto__/bad/%3Cscript%3E');
    await get('#reset').waitFor({state:'hidden'});
    assert.equal(await get('#outcome strong').textContent(),pair(data.formulas.total.pass,data.formulas.total.counted));
    assert.deepEqual(network,[]);
    assert.deepEqual(errors,[]);
    console.log(name+' verified 5 views, 10 measures, local files, function search, responsive layouts, keyboard selection and sharing offline.');
  }finally{await browser.close()}
}
async function main(){
  const data=require('../compatibility-data.cjs').verified();
  assert(fs.readFileSync(output,'utf8')===render(data),'Update the single-file report.');
  for(const ext of ['khartoum','xlsx']){
    assert(fs.statSync(path.resolve(__dirname,'../../../khartoum/examples/Compatibility.'+ext)).size>0);
  }
  const names=process.argv.slice(2);
  for(const name of names.length?names:['chromium'])await run(name,output,data);
}
if(require.main===module)main().catch(e=>{console.error(e);process.exitCode=1});
module.exports={run};
