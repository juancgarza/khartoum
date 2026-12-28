'use strict';
// Developer parity check. The private snapshot entry exists only inside
// this temporary test module. It is absent from both shipped CLI builds.
const fs=require('node:fs'),path=require('node:path');
const {isDeepStrictEqual:same}=require('node:util');
const {pathToFileURL}=require('node:url');
const {createRequire}=require('node:module');
const {chromium}=createRequire(require.resolve('../web/package.json'))('playwright-core');
const {prepare}=require('./build.cjs');
const clock=46383.25;
const html=pathToFileURL(path.resolve(process.env.KH_TEST_HTML||path.join(__dirname,'../Khartoum.html'))).href;
async function check(){
  const files=process.argv.slice(2).map(x=>path.resolve(x));
  if(!files.length){
    const dir=path.resolve(__dirname,'../examples');
    for(const f of fs.readdirSync(dir).sort())if(/\.(?:xlsx|khartoum)$/i.test(f))files.push(path.join(dir,f));
  }
  const output=path.resolve(__dirname,'dist/compare-'+process.pid+'.cjs');
  let factory;
  try{
    prepare({output,entry:`
      export function snapshot(bytes,kind,name,now){
        const session=openWorkbook(bytes,kind,name,{formulas:true},now);
        const scope=agentScope();
        let explanation=null;
        // Exercise a visible formula per workbook and compare every step.
        // Only aggregate counts reach the log.
        outer:for(const i of scope.tabs())for(const [key,input] of model.inputs[i]){
          if(!input.startsWith('='))continue;
          const x=key%maxCols,y=Math.floor(key/maxCols);
          if(!scope.visible(i,x,y)||!auditSource(auditId(i,x,y)))continue;
          const address=agentAddress(i,x,y);
          explanation=session.call('explain_formula',{address,limit:32});
          break outer;
        }
        return {explanation,links:session.call('worksheet_links',{limit:32}),
          cells:model.results.map(s=>[...s.cells].map(([k,c])=>[k,c.type,c.text,c.array]))};
      }`});
    factory=require(output);
  }finally{fs.rmSync(output,{force:true})}
  const totals={files:files.length,opened:0,sheets:0,cells:0,matched:0,links:0,linkedFormulas:0,partialMaps:0,explained:0,limited:0,steps:0,mismatches:0,errors:0};
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  try{
    let page;
    for(const [n,file] of files.entries()){
      if(!(n%25)){
        await page?.close();
        page=await browser.newPage({offline:true,locale:'en-US',timezoneId:'UTC'});
        await page.goto(html,{timeout:60000});
        await page.waitForFunction(()=>typeof model!=='undefined'&&model?.results?.length);
      }
      try{
        const bytes=fs.readFileSync(file),kind=path.extname(file).slice(1).toLowerCase(),name=path.parse(file).name;
        const {cells:actual,links,explanation}=factory().snapshot(bytes,kind,name,clock);
        const {cells:expected,links:mapResult,report}=await page.evaluate(({raw,name,kind,clock,address})=>{
          const bytes=fromBase64(raw);
          const source=kind==='xlsx'?fromExcel(bytes,name,true):JSON.parse(new TextDecoder('utf-8',{fatal:true}).decode(bytes));
          book=validateWorkbook(decodeBook(source));
          delete book.pendingResults;
          values=[];traceIndex=null;model=freshModel(null,clock);checkImportedResults();
          const report=address?agentSession({formulas:true}).call('explain_formula',{address,limit:32}):null;
          return {report,links:agentSession().call('worksheet_links',{limit:32}),
            cells:model.results.map(s=>[...s.cells].map(([k,c])=>[k,c.type,c.text,c.array]))};
        },{raw:bytes.toString('base64'),name,kind,clock,address:explanation?.address});
        if(!same(explanation,report)){
          console.error('Workbook',n+1,'has differing formula explanations');totals.mismatches++;
        }
        if(explanation?.limited)totals.limited++;
        else if(explanation){totals.explained++;totals.steps+=explanation.items.length}
        totals.opened++;totals.sheets+=expected.length;
        totals.links+=mapResult.total;totals.linkedFormulas+=mapResult.formulas;
        if(mapResult.partial)totals.partialMaps++;
        if(!same(links,mapResult)){
          console.error('Workbook',n+1,'has differing worksheet links');
          totals.mismatches++;
        }
        let mismatches=0;
        for(const [i,sheet] of expected.entries()){
          const map=new Map((actual[i]||[]).map(v=>[v[0],v]));
          for(const row of sheet){
            totals.cells++;
            if(same(row,map.get(row[0])))totals.matched++;
            else mismatches++;
            map.delete(row[0]);
          }
          mismatches+=map.size;
        }
        if(mismatches||actual.length!==expected.length){
          console.error('Workbook',n+1,'has',mismatches,'differing cells and',actual.length,'of',expected.length,'sheets');
          totals.mismatches++;
        }
      }catch{
        totals.errors++;
        console.error('Cannot compare workbook',n+1);
      }
      if(!((n+1)%25))console.log(n+1,'of',files.length,'workbooks checked');
    }
  }finally{await browser.close()}
  console.log(JSON.stringify(totals));
  if(totals.mismatches||totals.errors||!totals.cells)process.exitCode=1;
}
check().catch(e=>{console.error(e);process.exitCode=1});
