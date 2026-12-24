// Open real measurements in Khartoum, then export the result via the production
// application. Every displayed percentile must agree with the independent JSON.
'use strict';
const fs=require('node:fs');
const path=require('node:path');
const {pathToFileURL}=require('node:url');
const assert=require('node:assert/strict');
const {chromium}=require('../khartoum/web/node_modules/playwright-core');
const ExcelJS=require('../khartoum/web/node_modules/exceljs');
const tests=require('./results/engines.json'),browserBench=require('./results/browser.json');
const {engines,repeats,edits}=tests;
const ids=['khartoum','calc','hyperformula'],names=['Khartoum','Calc','HyperFormula'];
const receipts=require('./results/verified.json');
const runCount=receipts.protocol.repeats;
const real=receipts.summary;
assert.equal(receipts.engines.khartoum.version,engines.khartoum.wasmSha256);
const numbers=[10000,1000],tabNames=['TenK','OneK'];
const modes=['load','edit','fanout'];
const rawColors=['#571522','#28252c','#392321'];
const paper={bg:'#1c191e',color:'#fbf7f2',bold:true};
const strip={bg:'#38252b',color:'#ffd8d2',bold:true};
const highlight={bg:'#bb1e35',color:'#ffffff',bold:true};
const timing={format:'number',decimals:2,align:'right'};
const file=p=>path.resolve(__dirname,p);
const folder=file('../release');
fs.mkdirSync(folder,{recursive:true});
const column=i=>String.fromCharCode(65+i);

function tab(name,widths){
  return {name,rows:[],styles:{},widths:{...widths},heights:{},merges:[],charts:false,
    freezeRows:1,print:{orientation:'landscape',fit:'page',grid:false}};
}
function row(sheet,values,style){
  const nr=sheet.rows.push(values.map(v=>v==null?'':String(v)));
  if(style)for(let i=0;i<values.length;i++)sheet.styles[column(i)+nr]={...style};
  return nr;
}
function span(s,n,col,to){
  s.merges.push([col-1,n-1,to-1,n-1]);
}
function prose(s,key,text){
  const r=row(s,[key,text,'','','','',''],paper);
  s.styles['A'+r]=strip;
  s.styles['B'+r]={...paper,bold:false,wrap:true};
  span(s,r,2,7);
  s.heights[r-1]=45;
}
function header(s,n){
  s.heights[n-1]=35;
  s.styles['A'+n]=highlight;
  for(let x=1;x<7;x++)s.styles[column(x)+n]={...paper,align:'right'};
}
const median=range=>'MEDIAN('+range+')';
// Nearest rank, shared with report.cjs. PERCENTILE.INC interpolates instead.
const p95=range=>'SMALL('+range+',ROUNDUP(COUNT('+range+')*0.95,0))';

const summary=tab('Controls',[222,140,140,140,140,140,140]);
row(summary,['KHARTOUM  /  LAB','Sheet rows','10000','Milliseconds     •     Lower is faster','','',''],paper);
span(summary,1,4,7);
summary.heights[0]=45;
summary.styles.A1=highlight;
summary.styles.C1={...highlight,align:'center',choices:['10000','1000']};
summary.styles.D1={...paper,align:'right'};
row(summary,['TIME PER OPERATION','Median','','','95th percentile  /  nearest rank','',''],strip);
span(summary,2,2,4);span(summary,2,5,7);
const samples=tabNames.map((name,i)=>tab(name,[205,133,133,133,133,133,133]));
const areas={};
for(const [idx,s] of samples.entries()){
  const count=numbers[idx];
  delete s.print;
  row(s,['TRIAL  /  EDIT','NUMERIC','','','TEXT + IF','',''],strip);
  span(s,1,2,4);span(s,1,5,7);
  s.freezeRows=1;
  for(const [key,engine] of ids.entries()){
    const source=engines[engine].samples;
    const series=['numeric','conditional'].flatMap(kind=>modes.map(event=>source[kind+'-'+count][event]));
    const heading=row(s,[names[key],'Load','A1 edit','E1 edit','Load','A1 edit','E1 edit'],{...paper,bg:rawColors[key]});
    s.heights[heading-1]=37;
    for(let trial=0;trial<repeats;trial++)for(let m=0;m<edits;m++){
      const nr=row(s,['Trial '+(trial+1)+'  /  '+(m+1),...series.map((a,x)=>
        x%3===0?(m===0?a[trial]:''):a[trial*edits+m])]);
      if(!m)s.styles['A'+nr]=strip;
    }
    areas[engine]=[heading+1,s.rows.length];
  }
}
const expected={1000:{},10000:{}};
for(const [j,kind] of ['numeric','conditional'].entries()){
  if(j)row(summary,[]);
  header(summary,row(summary,[j?'TEXT + IF':'NUMERIC','Load','Edit A1','Edit E1','Load','Edit A1','Edit E1']));
  for(const [key,id] of ids.entries()){
    const [top,base]=areas[id],r=summary.rows.length+1;
    const values=[names[key]];
    for(const [op,fn] of [['median',median],['p95',p95]])for(const [k,mode] of modes.entries()){
      const col=column(k+1+3*j);
      const formula=tab=>fn(tab+'!'+col+top+':'+col+base);
      const addr=column(values.length)+r;
      values.push('=IF($C$1=10000,'+formula('TenK')+',IF($C$1=1000,'+formula('OneK')+',NA()))');
      for(const n of numbers)expected[n][addr]=engines[id].summary[kind+'-'+n][mode][op];
      summary.styles[addr]={...timing,...(key===0?{...paper,bg:rawColors[0]}:{})};
    }
    row(summary,values);
    summary.styles['A'+r]={...paper,bg:rawColors[key]};
  }
}
summary.plots=[2,7].map((y,i)=>({title:(i?'Text + IF':'Numeric')+'   /   Median E1 edit (ms)',kind:'bar',
  x:i?3:0,y:12,width:i?548:489,height:252,fields:[0,3],l:0,t:y,r:3,d:y+3,
  byRow:false,header:true,category:true,legend:false,labels:true,palette:'Blood'}));
while(summary.rows.length<22)row(summary,[]);
prose(summary,'Switch size','Use the dropdown in C1 to recalculate both tables and charts for 1,000 or 10,000 rows.');
prose(summary,'Timing',repeats+' sheets per engine and size. Each gets nine A1 edits and nine E1 edits. Calc includes local UNO calls.');
prose(summary,'Sources','TenK and OneK contain the raw trials. Browser uses a different worksheet. See Guide for the formulas.');

const browser=tab('Browser',[220,132,135,138,132,134,138]);
const local=tab('BrowserRuns',[200,150,150,150]);
delete local.print;
row(browser,['CHROMIUM','Median (ms)','','','95th percentile (ms)','',''],strip);
span(browser,1,2,4);span(browser,1,5,7);
header(browser,row(browser,['POPULATED CELLS','Load','A1 edit','Spill','Load','A1 edit','Spill']));
const uiExpected={};
for(const r of browserBench.results){
  const start=row(local,[r.filled.toLocaleString('en-US')+' cells','Load','A1 edit','Spill'],strip)+1;
  const per=r.samples.edit.length/r.samples.load.length;
  for(let j=0;j<r.samples.edit.length;j++)row(local,['Trial '+(1+Math.floor(j/per))+'  /  '+(1+j%per),
    j%per?'':r.samples.load[j/per],r.samples.edit[j],j%per?'':r.samples.spill[j/per]]);
  const bottom=local.rows.length;
  const y=browser.rows.length+1;
  const values=[r.filled];
  for(const [op,fn] of [['median',median],['p95',p95]])for(const [k,mode] of ['load','edit','spill'].entries()){
    const col=column(k+1),addr=column(values.length)+y;
    values.push('='+fn('BrowserRuns!'+col+start+':'+col+bottom));
    browser.styles[addr]={...timing,decimals:1};
    uiExpected[addr]=r.summary[mode][op];
  }
  row(browser,values);
  browser.styles['A'+y]={...paper,format:'number',decimals:0};
}
row(browser,[]);
prose(browser,'Separate workload','Each row contains nine numeric inputs and one multiplication. A final SUM reads all products.');
prose(browser,'Timing','Includes the worksheet update, synchronous layout and the total read. The next paint and deferred persistence are excluded.');
prose(browser,'Spill test','A fresh sheet uses SEQUENCE(rows,2). The three sizes produce 200, 2,000 and 20,000 values.');
prose(browser,'Samples',browserBench.repeats+' loads, '+browserBench.results[0].samples.edit.length+' A1 edits and '+browserBench.repeats+' spills per size. See BrowserRuns for every observation.');
browser.plots=[{title:'Chromium   /   Median latency (ms)',kind:'column',header:true,category:true,palette:'Blood',
  legend:true,labels:true,byRow:false,x:0,y:11,width:936,height:320,l:0,t:1,r:3,d:4}];

const guide=tab('Guide',[210,140,140,140,140,140,140]);
row(guide,['KHARTOUM','Engine comparison  /  '+tests.measuredAt.slice(0,10),'','','','',''],highlight);
span(guide,1,2,7);
prose(guide,'System',tests.system.cpu+' · '+tests.system.parallelism+' logical CPUs · Linux · Node '+tests.system.node);
prose(guide,'Engines',engines.khartoum.version+' · '+engines.calc.version+' · HyperFormula '+engines.hyperformula.version);
prose(guide,'Numeric','Column A holds row numbers. B contains 2. C multiplies A by B and the shared rate in E1. D1 totals C.');
prose(guide,'Text + IF','B alternates PRO and REG. Only PRO rows use the shared rate. C1 contains =IF(B1="PRO",A1*$E$1,A1).');
prose(guide,'Load','An initialized engine receives all inputs and formulas. The timer includes calculation and reading the total.');
prose(guide,'Edits','Edit A1 for one row. Edit E1 to change the rate across rows. Every edited total was checked independently.');
prose(guide,'Interfaces','Khartoum runs Blood Wasm in Node. HyperFormula uses its public JavaScript API. Calc uses a local UNO pipe and native fill.');
prose(guide,'Percentiles','Median uses MEDIAN. For p95, take the sample at the rank found by rounding 0.95 times the sample count up.');
prose(guide,'Replicates','Three rounds on the same VM. Each engine runs first, second and third once. One warm-up per case and round is excluded.');
prose(guide,'Chromium',browserBench.chromium+' · offline worksheet · '+browserBench.viewport.width+' × '+browserBench.viewport.height+' viewport');
prose(guide,'Wasm SHA-256',engines.khartoum.wasmSha256);
prose(guide,'Verified 400','Zeyao Ma et al., SpreadsheetBench (2024) and Verified with Shortcut.ai (2025). Adapted workbook measurements, CC BY-SA 4.0.');
prose(guide,'Scope','One completed file per task. Saved formula values may be stale. This is a calculation test, separate from the task-completion benchmark.');
prose(guide,'Original files','https://github.com/RUCKBReasoning/SpreadsheetBench');
prose(guide,'License','https://creativecommons.org/licenses/by-sa/4.0/');
prose(guide,'Source SHA-256',receipts.dataset.sha256);
const replay=tab('Verified',[202,149,149,149,138,138,138]);
const runs=tab('FileRuns',[159,139,139,139,139,139,139]);
const files=tab('FileMedians',[143,112,112,112,112,112,112,98,98,105,105]);
const sizes=tab('BySize',[225,135,135,135,135,135,135]);
const ledger=tab('Corpus',[160,219,120,122,112,126,133,130,115,119,119,124]);
for(const t of [runs,files,ledger])delete t.print;
row(ledger,['CASE','FILTER','Formulas','Khartoum','Calc','HyperFormula','KH all','Calc all','HF all','Tabs','Open ms','XLSX match'],strip);
row(files,['CASE','KH load','Calc load','HF load','KH edit','Calc edit','HF edit','Formulas','Changed','First L','First E'],strip);
row(runs,['CASE  /  TRIAL','KH load','Calc load','HF load','KH edit','Calc edit','HF edit'],strip);
const fileExpected={};
const sizeExpected={};
const linked={};
const verifiedExpected={};
const precision={...timing,decimals:3};
const caseNames={'35742':'Horse show','50916':'School timetable','47766':'Annual bonuses','46121':'Monthly expenses'};
for(const c of receipts.cases){
  const source=c.checks;
  const n=ledger.rows.length+1;
  const flag=c.excluded||(source.load?'Different results':source.edit?'Load only':'Load and edit');
  row(ledger,['Case '+c.id,flag,c.formulas,
    ...ids.map(k=>source?.engines[k].matched),
    ...ids.map((k,i)=>source?'=IF('+column(i+3)+n+'=C'+n+',1,0)':''),
    c.sheets,c.open.status==='opened'?c.open.elapsed:c.open.status,c.open.agreed]);
  ledger.styles['K'+n]={...timing,decimals:1};
}
const inOrder=receipts.cases.filter(c=>c.times).sort((a,b)=>a.formulas-b.formulas);
for(const c of inOrder){
  const source=c.checks;
  const top=runs.rows.length+1;
  const nr=files.rows.length+1;
  const series=['load','edit'].flatMap(k=>ids.map(e=>c.times[e][k]));
  for(let t=0;t<runCount;t++){
    const i=row(runs,[c.id+'  /  '+(t+1),...series.map(a=>a?.[t])]);
    if(t%9===0)runs.styles['A'+i]=strip;
  }
  const values=series.map((a,x)=>{
    if(!a)return '';
    const col=column(x+1);
    files.styles[col+nr]=precision;
    fileExpected[col+nr]=a.slice().sort((l,r)=>l-r)[Math.floor(runCount/2)];
    return '='+median('FileRuns!'+col+top+':'+col+runs.rows.length);
  });
  linked[c.id]=nr;
  const first=['B','E'].map((start,i)=>{
    if(i&&!source.changed)return '';
    const block=start+nr+':'+['D','G'][i]+nr;
    return '=MATCH(MIN('+block+'),'+block+',0)';
  });
  row(files,['Case '+c.id,...values,c.formulas,source.changed,...first]);
  if(caseNames[c.id])files.styles['A'+nr]=highlight;
}
for(const mode of ['times','fastest']){
  const title=mode==='times'?'MEDIAN TIME (ms)':'FASTEST FILES';
  const top=row(sizes,[title,'Load and calculate','','','Change one input','',''],strip);
  span(sizes,top,2,4);span(sizes,top,5,7);
  sizes.heights[top-1]=39;
  header(sizes,row(sizes,['FORMULAS   /   L · E',...names,...names]));
  let start=2;
  for(const g of [...Object.values(real.groups),real]){
    if(g===real)start=2;
    const end=start+g.load.files-1,n=sizes.rows.length+1;
    const r=[(g.label?.split(' ')[0]||'All')+'    /    '+g.load.files+' · '+g.edit.files];
    for(const [i,op] of ['load','edit'].entries())for(const [j,id] of ids.entries()){
      const key=column(r.length)+n;
      const col=mode==='times'?column(r.length):['J','K'][i];
      const area='FileMedians!'+col+start+':'+col+end;
      if(mode==='times'){
        r.push('='+median(area));
        sizeExpected[key]=g.times[op][id].median;
        sizes.styles[key]=precision;
      }else{
        r.push('=COUNTIF('+area+','+(j+1)+')');
        sizeExpected[key]=g.fastest[op][id];
      }
    }
    row(sizes,r);
    sizes.styles['A'+n]=g===real?highlight:paper;
    start=end+1;
  }
  row(sizes,[]);
}
prose(sizes,'Groups','Group by the original formula count. L and E are the numbers of eligible load and edit cases. Each case contributes one median.');
prose(sizes,'Fastest files','For each workbook, count the engine with the smallest median. In FileMedians, First L and First E use 1 for Khartoum, 2 for Calc and 3 for HyperFormula.');
prose(sizes,'Interpretation','The 100+ group includes only five edits. HyperFormula leads within each edit group. Khartoum leads across all edits pooled together.');
prose(sizes,'Read the data','FileMedians is sorted by original formula count, independent of the measured timings. FileRuns contains the 27 raw trials for each workbook.');
function actual(s,column,end=s.rows.length){
  return s.name+'!'+column+'2:'+column+end;
}
row(replay,['KHARTOUM  /  BLOOD','SpreadsheetBench Verified     •     '+real.corpus.files+' workbooks     /     '+real.corpus.formulas.toLocaleString('en-US')+' formulas','','','','',''],paper);
span(replay,1,2,7);
replay.styles.A1=highlight;
replay.heights[0]=44;
row(replay,['SAVED RESULTS',real.screened.files+' comparable workbooks','','LOAD  /  '+real.load.files+' files','','EDIT  /  '+real.edit.files+' files',''],strip);
span(replay,2,2,3);span(replay,2,4,5);span(replay,2,6,7);
header(replay,row(replay,['ENGINE','Files matched','Cells matched','Median ms','P95 ms','Median ms','P95 ms']));
for(const [j,k] of ids.entries()){
  const n=replay.rows.length+1;
  const r=[names[j],'=SUM('+actual(ledger,column(j+6))+')','=SUM('+actual(ledger,column(j+3))+')'];
  verifiedExpected['B'+n]=real.coverage[k].files;
  verifiedExpected['C'+n]=real.coverage[k].formulas;
  for(const [i,op] of ['load','edit'].entries())for(const [stat,fn] of [['median',median],['p95',p95]]){
    const addr=column(r.length)+n;
    r.push('='+fn(actual(files,column(i*3+j+1))));
    verifiedExpected[addr]=real.times[op][k][stat];
    replay.styles[addr]=precision;
  }
  row(replay,r);
  replay.styles['A'+n]={...paper,bg:rawColors[j]};
}
replay.plots=[1,3].map((field,i)=>({title:i?'Median calculation time on load (ms)':'All saved results matched  /  '+real.screened.files+' files',kind:'bar',
  x:i?3:0,y:7,width:i?535:480,height:238,fields:[0,field],l:0,t:2,r:field,d:5,
  byRow:false,header:true,category:true,legend:false,labels:true,palette:'Blood'}));
while(replay.rows.length<17)row(replay,[]);
header(replay,row(replay,['REAL EXAMPLES','Case','Formulas','Task','Khartoum','Calc','HyperFormula']));
for(const [id,task] of [['35742','load'],['50916','edit'],['47766','edit'],['46121','load']]){
  const nr=linked[id];
  const n=replay.rows.length+1;
  const values=ids.map((_,j)=>{
    const from=column(j+(task==='load'?1:4))+nr,addr=column(j+4)+n;
    replay.styles[addr]=precision;
    verifiedExpected[addr]=fileExpected[from];
    return '=FileMedians!'+from;
  });
  row(replay,[caseNames[id],id,'=FileMedians!H'+nr,task==='edit'?'Edit (ms)':'Load (ms)',...values]);
  verifiedExpected['C'+n]=receipts.cases.find(c=>c.id===id).formulas;
  replay.styles['A'+n]=strip;
}
row(replay,[]);
prose(replay,'Compare','Smaller times are faster. Each file gets equal weight. Calc uses a local UNO pipe. Timers exclude opening the XLSX.');
prose(replay,'Recalculate',runCount+' trials per file. FileRuns holds the raw milliseconds. FileMedians computes each median. This sheet summarizes those medians.');
prose(replay,'Coverage','See Corpus for all 400 files. Each file counts as a match only if every formula agrees with its saved value. Blank cells mean untested.');
prose(replay,'XLSX import',real.opened.files+' files opened in Chromium. An open file can still have formula errors. Corpus lists open times and the number of matching results.');
prose(replay,'Explore','BySize breaks out three formula counts. Controls has a row selector in C1. Browser measures a separate worksheet. See Guide for sources and setup.');
const workbook={name:'Khartoum Benchmarks',index:0,sheets:[replay,sizes,files,ledger,runs,summary,browser,...samples,local,guide]};


function checkValues(bookName,actual,correct){
  for(const [cell,target] of Object.entries(correct)){
    assert(actual[cell]!=null&&actual[cell]!==''&&Math.abs(Number(actual[cell])-target)<1e-8,
      bookName+'!'+cell+': expected '+target+', got '+actual[cell]);
  }
}
async function build(){
  const browserApp=await chromium.launch({executablePath:process.env.CHROME});
  try{
    const page=await browserApp.newPage({viewport:{width:1280,height:960},offline:true});
    const errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    await page.goto(pathToFileURL(file('../khartoum/Khartoum.html')).href);
    await page.waitForFunction(()=>window.khartoumReady);
    await page.evaluate(w=>{loadBook(w);select(3,3)},workbook);
    async function compare(source){
      const data=await page.evaluate(({cells,ui,overview,files,sizes})=>{
        const sheet=name=>book.sheets.findIndex(t=>t.name===name);
        const read=(i,list)=>Object.fromEntries(list.map(addr=>{
          const [x,y]=position(addr);
          return [addr,model.getCell(i,y+1,x+1)?.text];
        }));
        const primary=read(sheet('Verified'),overview);
        const paired=read(sheet('FileMedians'),files);
        const controls=sheet('Controls');
        switchTo(controls);
        const initial=read(controls,cells);
        writeCells(()=>set(2,0,'1000'));
        const small=read(controls,cells);
        writeCells(()=>set(2,0,'10000'));
        const full=read(controls,cells);
        switchTo(sheet('Verified'));
        select(3,3);
        return {initial,small,full,ui:read(sheet('Browser'),ui),primary,paired,bySize:read(sheet('BySize'),sizes)};
      },{cells:Object.keys(expected[10000]),ui:Object.keys(uiExpected),
        overview:Object.keys(verifiedExpected),files:Object.keys(fileExpected),sizes:Object.keys(sizeExpected)});
      checkValues(source,data.initial,expected[10000]);
      checkValues(source,data.small,expected[1000]);
      checkValues(source,data.full,expected[10000]);
      checkValues(source,data.ui,uiExpected);
      checkValues(source,data.primary,verifiedExpected);
      checkValues(source,data.paired,fileExpected);
      checkValues(source,data.bySize,sizeExpected);
      console.log(source,'verified',Object.keys(verifiedExpected).length,'headline values,',Object.keys(sizeExpected).length,'group results,',Object.keys(fileExpected).length,
        'per-file medians, 72 controls and 18 Chromium statistics. Row switch works in both directions.');
    }
    await compare('Native workbook');
    await page.evaluate(()=>document.fonts.ready);
    await page.waitForFunction(()=>document.getElementById('toast').hidden);
    if(process.env.SCREENSHOT)await page.screenshot({path:process.env.SCREENSHOT});
    const payload=await page.evaluate(async()=>({
      native:serializeBook(),excel:toBase64(excelBytes()),
      html:await portableFile({database:false,macros:false,queries:false}).text()
    }));
    const xlsx=Buffer.from(payload.excel,'base64');
    const external=new ExcelJS.Workbook();
    await external.xlsx.load(xlsx);
    assert.equal(external.worksheets.length,workbook.sheets.length);
    let count=0;
    for(const [name,stats] of [['Controls',expected[10000]],['Browser',uiExpected],['Verified',verifiedExpected],
      ['FileMedians',fileExpected],['BySize',sizeExpected]]){
      const tab=external.getWorksheet(name),cells={};
      for(const addr of Object.keys(stats)){
        // ExcelJS drops zero when copying cell.value. Read the cached result directly.
        const v=tab.getCell(addr);
        assert(v.formula&&typeof v.result==='number',name+'!'+addr+' should contain a formula and a cached number');
        cells[addr]=v.result;
        count++;
      }
      checkValues(name,cells,stats);
    }
    console.log('ExcelJS read the exported formulas and all',count,'checked cached numbers.');
    await page.evaluate(s=>{
      const w=fromExcel(fromBase64(s),'Reopened');
      loadBook(w);
    },payload.excel);
    await compare('OOXML import');
    const standalone=path.resolve(folder,'Khartoum-Benchmark-Workbook.html');
    fs.writeFileSync(standalone,payload.html);
    await page.goto(pathToFileURL(standalone).href);
    await page.waitForFunction(()=>window.khartoumReady&&book.sheets[0].name==='Verified');
    await compare('Self-contained HTML');
    assert.deepEqual(errors,[]);
    fs.writeFileSync(file('Khartoum-Benchmarks.khartoum'),payload.native+'\n');
    fs.writeFileSync(file('Khartoum-Benchmarks.xlsx'),xlsx);
  }finally{await browserApp.close()}
}
build().catch(e=>{console.error(e);process.exitCode=1});
