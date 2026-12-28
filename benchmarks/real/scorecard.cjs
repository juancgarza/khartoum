// Generate a live report in both the standalone worksheet and Excel.
// The assertions below use the published counts, independent of worksheet formulas.
'use strict';
const fs=require('node:fs'),path=require('node:path'),os=require('node:os');
const {pathToFileURL}=require('node:url');
const assert=require('node:assert/strict');
const {chromium}=require('../../khartoum/web/node_modules/playwright-core');
const ExcelJS=require('../../khartoum/web/node_modules/exceljs');
const {build,groups,options}=require('./scorecard-book.cjs');
const root=path.resolve(__dirname,'../..');
const base=require('../results/verified.json'),features=require('../results/structure.json');
const functions=require('../results/functions.json');
const ratio=(a,b)=>b?a/b:'n/a';

function expected(report,label){
  const s=report.summary,all=label===options[0];
  const subset=report.cases.filter((r,i)=>all||groups[base.cases[i].excluded??'screened']===label);
  const group=Object.keys(groups).find(k=>groups[k]===label);
  const c=all?s.recalculation:s.strata[group]??{live:0,formulas:0,cached:0,matched:0};
  const count=fn=>subset.reduce((sum,row)=>sum+fn(row),0);
  const values=[all?s.opened:subset.length,all?s.sheets:count(r=>r.open.tabs),
    all?s.withWarnings:count(r=>r.open.warnings>0),c.live,c.cached,c.matched,c.cached-c.matched,
    c.formulas-c.cached,ratio(c.matched,c.cached),count(r=>r.save.stable||0),count(r=>r.save.recomputed||0),
    c.cached?'Matched / saved answers':'No saved answers'];
  return Object.fromEntries(values.map((value,i)=>[i===11?'A15':'B'+(4+i),value]));
}
const fraction=(a,b)=>b?a/b:0;
const selection=r=>({A9:r.label,B9:r.books,C9:r.first,D9:r.exact,E9:r.wrong,F9:r.books-r.wrong-r.exact,
  G9:fraction(r.exact,r.books),H9:r.checks});
function lookupRow(r){
  return r?[r.name,r.status,r.cases,r.skip,r.counted,r.pass,r.counted-r.pass,r.counted?r.pass/r.counted:'—',r.multiple]
    :['No entry',...Array(8).fill('—')];
}
function lookupSummary(r){
  if(!r)return 'Unknown name. Try SUM.';
  if(!r.cases)return 'No GRID cases';
  if(!r.counted)return 'All cases skipped';
  return r.pass+' of '+r.counted+' scored cases matched';
}
async function changeLookup(p,extra,context){
  const items=extra.formulas.index.items;
  await p.evaluate(()=>switchTo(book.sheets.findIndex(s=>s.name==='Lookup')));
  for(const label of ['  sum  ','BESSELI','RAND','JOIN','ADD','TRUE','FALSE','FORECAST.ETS.SEASONALITY','NoName','*','XLOOKUP']){
    const values=await p.evaluate(label=>{
      writeCells(()=>set(1,1,typedEntry(label,1,1)));
      return {A3:model.getCell(book.index,3,1).text,...Object.fromEntries(seq(9).map(i=>{
        const c=model.getCell(book.index,5,i+1);
        return [ref(i,4),c?.type===1?Number(c.text):c?.text??null];
      }))};
    },label);
    const item=items.find(r=>r.name===label.trim().toUpperCase());
    const row=lookupRow(item);
    compare(context+' · Lookup '+label,values,{A3:lookupSummary(item),...Object.fromEntries(row.map((v,i)=>['ABCDEFGHI'[i]+5,v]))});
  }
  await p.evaluate(()=>{switchTo(0);select(1,1)});
}
function reviewAnswers(d){
  const Excel={},Lookup={},Archive={},Pairs={},Investigate={},Recovery=selection(d.fixes[0]);
  const put=(tab,n,letters,values)=>values.forEach((v,i)=>{tab[letters[i]+n]=v});
  d.formulas.items.forEach((r,i)=>put(Excel,i+5,'EGH',[r.counted,r.counted-r.pass,fraction(r.pass,r.counted)]));
  const f=d.formulas.total;
  put(Excel,13,'BCDEFGH',[f.files,f.cases,f.skip,f.counted,f.pass,f.counted-f.pass,fraction(f.pass,f.counted)]);
  Excel.C15=d.formulas.items.reduce((n,r)=>n+fraction(r.pass,r.counted),0)/d.formulas.items.length;
  const {items,rest}=d.formulas.index;
  Lookup.A3=lookupSummary(items.find(r=>r.name==='XLOOKUP'));
  put(Lookup,5,'ABCDEFGHI',lookupRow(items.find(r=>r.name==='XLOOKUP')));
  [...items,...rest].forEach((r,i)=>put(Lookup,i+8,'EGH',[r.counted,r.counted-r.pass,r.counted?r.pass/r.counted:'—']));
  d.archive.items.forEach((r,i)=>put(Archive,i+5,'FG',[r.checked-r.matched,fraction(r.matched,r.checked)]));
  const a=d.archive.total;
  put(Archive,9,'BCDEFGHI',[a.files,a.checked,a.exact,a.matched,a.checked-a.matched,
    fraction(a.matched,a.checked),a.withAnswers,a.allMatched]);
  Archive.G12=fraction(a.allMatched,a.withAnswers);
  const {matches:c}=d.archive.sources;
  Archive.F15=c.after;
  Archive.B18=c.files;
  Archive.I18=fraction(d.archive.sources.fullyMatched,c.files);
  Archive.I15=c.checked?c.after/c.checked:'—';
  d.pairs.items.forEach((r,i)=>put(Pairs,i+5,'DE',[r.pairs-r.verified,fraction(r.verified,r.pairs)]));
  const p=d.pairs.total,t=d.pairs.target;
  put(Pairs,8,'BCDEFGH',[p.pairs,p.verified,p.pairs-p.verified,fraction(p.verified,p.pairs),p.changed,p.bothChanged,p.revised]);
  put(Pairs,11,'DEH',[t.attempted-t.proposed,fraction(t.proposed,t.attempted),fraction(t.checks,t.proposed)]);
  const v=d.investigation,runs=v.complete+v.limited;
  v.leads.forEach((r,i)=>{Investigate['C'+(i+5)]=fraction(r.books,runs)});
  Object.assign(Investigate,{B13:runs,C13:runs?1:0,F9:v.files,F11:0,H11:fraction(v.calendar.suggested,v.dates.suggested)});
  d.fixes.forEach((r,i)=>{
    put(Recovery,i+5,'FG',[r.books-r.exact-r.wrong,fraction(r.exact,r.books)]);
    put(Recovery,i+12,'DG',[fraction(r.silentExact,r.silent),fraction(r.first,r.books)]);
  });
  return {Excel,Lookup,Archive,Pairs,Investigate,Recovery};
}
async function changeOriginals(p,extra,context){
  await p.evaluate(()=>switchTo(book.sheets.findIndex(s=>s.name==='Recovery')));
  for(const r of [...extra.fixes.slice(1),extra.fixes[0]]){
    await choose(p,r.label);
    const values=await p.evaluate(()=>Object.fromEntries(seq(8).map(i=>{
      const c=model.getCell(book.index,9,i+1);
      return [ref(i,8),c?.type===1?Number(c.text):c?.text??null];
    })));
    compare(context+' · '+r.label,values,selection(r));
  }
  await p.evaluate(()=>{switchTo(0);select(1,1)});
}

function answers(report,extra){
  const Overview=expected(report,options[0]),Files={},Recheck={},Functions={},Structure={};
  const put=(tab,n,letters,values)=>values.forEach((v,i)=>{tab[letters[i]+n]=v});
  for(const [i,label] of [...options.slice(1),options[0]].entries()){
    const a=expected(report,label);
    put(Overview,i+5,'EFGHI',[a.B4,a.B7,a.B8,a.B9,a.B12]);
  }
  for(const [i,r] of report.cases.entries()){
    const b=base.cases[i],diff=b.cached-(r.calculation?.matched??0),missing=b.formulas-b.cached;
    const status=!b.formulas?'No formulas':missing?'Incomplete':diff?'Review':'Match';
    put(Files,i+2,'CJK',[status,diff,missing]);
  }
  for(const [i,r] of report.rechecks.entries()){
    put(Recheck,i+5,'CDFG',[r.before.checked,r.before.matched,r.after.improved,r.after.changes]);
  }
  Recheck.C14='Seven edits reversed';
  Recheck.C17=report.summary.troubleshooting.trailing;
  for(const [i,r] of functions.results.entries())put(Functions,i+5,'DG',[r.matched/r.cases,r.matchedCells/r.cells]);
  for(const [i,key] of Object.keys(features.counts).sort().entries()){
    const {source,matched,output}=features.counts[key];
    put(Structure,i+5,'FG',[source-matched,output-matched]);
  }
  return {Overview,Files,Recheck,Functions,Structure,...reviewAnswers(extra),Readme:{}};
}
function compare(context,values,target){
  assert.equal(Object.keys(values).length,Object.keys(target).length,context+' formula count');
  for(const [cell,wanted] of Object.entries(target)){
    const v=values[cell],match=typeof wanted==='string'?v===wanted:
      typeof v==='number'&&Number.isFinite(v)&&Math.abs(v-wanted)<1e-10;
    assert(match,context+'!'+cell+' wanted '+wanted+', got '+v);
  }
}
function checkInputs(ws,source){
  let count=0;
  for(const [y,row] of source.rows.entries())for(const [x,text] of row.entries()){
    if(!text)continue;
    const cell=ws.getCell(y+1,x+1),where=ws.name+'!'+cell.address;
    if(text.startsWith('=')){
      // XLSX uses the fully qualified spelling of a structured row reference.
      const formula=text.slice(1).replace(/Runs\[@(\w+)\]/g,'Runs[[#This Row],[$1]]');
      assert.equal(cell.formula,formula,where+' formula');
    }else{
      const value=/^\d+$/.test(text)?Number(text):text.replace(/^'/,'');
      assert.equal(cell.value,value,where+' input');
      count++;
    }
  }
  return count;
}
async function readExcel(bytes,wanted,report,source){
  const book=new ExcelJS.Workbook();
  await book.xlsx.load(bytes);
  assert.deepEqual(book.worksheets.map(w=>w.name),Object.keys(wanted));
  let count=0,inputs=0;
  for(const [i,ws] of book.worksheets.entries()){
    inputs+=checkInputs(ws,source.sheets[i]);
    const values={};
    ws.eachRow(row=>row.eachCell(cell=>{
      if(!cell.formula)return;
      values[cell.address]=cell.result;count++;
    }));
    compare('XLSX '+ws.name,values,wanted[ws.name]);
  }
  const overview=book.getWorksheet('Overview');
  assert.equal(overview.getCell('B2').value,options[0]);
  const list=overview.getCell('B2').dataValidation;
  assert.equal(list.type,'list');assert.equal(list.formulae[0],'"'+options.join(',')+'"');
  assert.equal(book.getWorksheet('Recovery').getCell('B2').dataValidation.type,'list');
  const files=book.getWorksheet('Files');
  assert(files.getTable('Runs'));
  for(const [i,row] of report.cases.entries())assert.equal(files.getCell('A'+(i+2)).value,'SB-'+row.id);
  assert.deepEqual([14,15,16].map(n=>book.getWorksheet('Readme').getCell('B'+n).value),
    [report.dataset,report.appSha256,report.wasmSha256]);
  console.log('ExcelJS verified the table, selectors, digests, '+inputs+' inputs and '+count+' formulas with cached results.');
}
async function readBrowser(p,context,wanted){
  const sheets=await p.evaluate(()=>book.sheets.map((s,i)=>{
    const formulas={};
    for(const [x,y,text] of entries(s)){
      if(!String(text).startsWith('='))continue;
      const c=model.getCell(i,y+1,x+1);
      formulas[ref(x,y)]=c?.type===1?Number(c.text):c?.text??null;
    }
    return [s.name,formulas];
  }));
  assert.deepEqual(sheets.map(s=>s[0]),Object.keys(wanted));
  for(const [name,values] of sheets)compare(context+' '+name,values,wanted[name]);
}
async function changeGroups(p,report,context){
  for(const label of [...options.slice(1),options[0]]){
    const values=await p.evaluate(label=>{
      writeCells(()=>set(1,1,label));
      return Object.fromEntries(seq(12).map(i=>{
        const c=model.getCell(0,i+4,i===11?1:2);
        return [i===11?'A15':'B'+(i+4),c?.type===1?Number(c.text):c?.text??null];
      }));
    },label);
    compare(context+' '+label,values,expected(report,label));
  }
  console.log(context+': '+options.length+' groups, including empty comparison sets, recalculated correctly.');
}
async function choose(p,label){
  await p.locator('#cell-B2 .dropdown').click();
  await p.getByRole('button',{name:label,exact:true}).click();
}
async function layout(p,shotDir){
  await p.waitForFunction(()=>$('toast').hidden);
  const length=await p.evaluate(()=>book.sheets.length);
  for(let i=0;i<length;i++){
    if(i)await p.evaluate(n=>switchTo(n),i);
    await p.evaluate(()=>new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(done))));
    const clipped=await p.locator('td[role=gridcell] > span:first-child').evaluateAll(cells=>
      cells.filter(el=>el.textContent&&el.clientWidth&&el.scrollWidth>el.clientWidth).map(el=>el.textContent));
    assert.deepEqual(clipped,[],'Clipping on tab '+i+' '+JSON.stringify(clipped.slice(0,4)));
    if(shotDir)await p.screenshot({path:path.join(shotDir,'scorecard-'+i+'.png')});
  }
  await p.evaluate(()=>{switchTo(0);select(1,1)});
}

async function generate(report,folder,extra){
  const workbook=build(report,base,functions,features,extra),wanted=answers(report,extra);
  const errors=[],dir=fs.mkdtempSync(path.join(os.tmpdir(),'Khartoum results '));
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  try{
    async function open(file,width,height){
      const p=await browser.newPage({viewport:{width,height},offline:true});
      p.on('pageerror',e=>errors.push(e.message));
      p.on('request',r=>{if(/^https?:/i.test(r.url()))errors.push('Network request')});
      await p.goto(pathToFileURL(file).href);
      await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
      return p;
    }
    const p=await open(path.join(root,'khartoum/Khartoum.html'),1600,970);
    await p.evaluate(w=>{loadBook(w);select(1,1)},workbook);
    const registry=await p.evaluate(()=>Array.from(new Set(catalog.filter(implemented).map(f=>f.name))).sort());
    assert.deepEqual(registry,extra.formulas.index.items.filter(f=>f.status!=='Unlisted').map(f=>f.name));
    await readBrowser(p,'Workbook',wanted);
    await layout(p,process.env.SCREENSHOT_DIR);
    const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
    const data=await p.evaluate(async()=>({native:serializeBook(),excel:toBase64(excelBytes()),
      page:await portableFile({database:false,macros:false,queries:false}).text()}));
    const excel=Buffer.from(data.excel,'base64');
    await readExcel(excel,wanted,report,workbook);
    await changeGroups(p,report,'Workbook');
    await changeOriginals(p,extra,'Workbook');
    await changeLookup(p,extra,'Workbook');
    await p.evaluate(bytes=>loadBook(fromExcel(fromBase64(bytes),'Checked')),data.excel);
    await readBrowser(p,'Reopened XLSX',wanted);
    await changeGroups(p,report,'Reopened XLSX');
    await changeOriginals(p,extra,'Reopened XLSX');
    await changeLookup(p,extra,'Reopened XLSX');
    await choose(p,'External');
    assert.equal(await p.evaluate(()=>+valueAt(1,9)),expected(report,'External').B10);
    await p.close();
    const title='Khartoum-Compatibility',file=path.join(dir,title+'.html');
    fs.writeFileSync(file,data.page);
    const phone=await open(file,390,844);
    await readBrowser(phone,'Portable HTML',wanted);
    assert(await phone.evaluate(()=>$('cell-B12').getBoundingClientRect().right<=innerWidth));
    await phone.waitForFunction(()=>$('toast').hidden);
    if(process.env.SCREENSHOT_DIR)await phone.screenshot({path:path.join(process.env.SCREENSHOT_DIR,'scorecard-phone.png')});
    await choose(phone,'External');
    assert.equal(await phone.evaluate(()=>+valueAt(1,9)),expected(report,'External').B10);
    await choose(phone,'All files');
    await readBrowser(phone,'Reset',wanted);
    await phone.close();assert.deepEqual(errors,[]);
    fs.mkdirSync(folder,{recursive:true});
    for(const [ext,dataFile] of Object.entries({xlsx:excel,khartoum:data.native+'\n',html:data.page,pdf})){
      fs.writeFileSync(path.join(folder,title+'.'+ext),dataFile);
    }
    console.log('Saved the workbook, tested XLSX, one-page PDF and offline HTML under '+folder);
  }finally{
    await browser.close();
    fs.rmSync(dir,{force:true,recursive:true});
  }
}
function publicWorkbook(report,extra){
  return {...build(report,base,functions,features,extra),version:2};
}
async function checkExamples(report,extra){
  const dir=path.join(root,'khartoum/examples');
  const native=JSON.parse(fs.readFileSync(path.join(dir,'Compatibility.khartoum'),'utf8'));
  const workbook=publicWorkbook(report,extra);
  assert.deepEqual(native,workbook,'Regenerate the compatibility workbook with npm run scorecard.');
  await readExcel(fs.readFileSync(path.join(dir,'Compatibility.xlsx')),answers(report,extra),report,workbook);
}
async function main(){
  const check=process.argv.includes('--check');
  const report=require('../results/parity.json');
  const {installed}=require('./recorded.cjs'),{summarize}=require('./check-parity.cjs');
  for(const [key,value] of Object.entries(installed()))assert.equal(report[key],value,key);
  assert.equal(report.dataset,base.dataset.sha256);
  assert.deepEqual(report.summary,summarize(report));
  for(const source of [features,functions]){
    assert.equal(source.app,report.appSha256);assert.equal(source.wasm,report.wasmSha256);
  }
  const extra=require('./compatibility-data.cjs').verified();
  if(!check){
    const dir=path.join(root,'release');
    await generate(report,dir,extra);
    for(const ext of ['xlsx','khartoum']){
      fs.copyFileSync(path.join(dir,'Khartoum-Compatibility.'+ext),path.join(root,'khartoum/examples/Compatibility.'+ext));
    }
  }
  await checkExamples(report,extra);
}
if(require.main===module)main().catch(e=>{console.error(e);process.exitCode=1});
module.exports={generate,answers,readExcel,publicWorkbook};
