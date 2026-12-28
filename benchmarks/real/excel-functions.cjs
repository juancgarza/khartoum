// Compare untimed recalculations to results saved by Excel, both before
// and after a Khartoum XLSX round trip. No other engine runs these cases.
'use strict';
const {strict:assert}=require('node:assert');
const fs=require('node:fs'),path=require('node:path'),{pathToFileURL}=require('node:url');
const {chromium}=require('../../khartoum/web/node_modules/playwright-core');
const {root,sha,download}=require('./excel-examples.cjs');
const app=path.join(root,'khartoum/Khartoum.html');
const folder=process.env.FORMULA_FILES||path.resolve(__dirname,'../.out/formulas');
const revision='88666225c62fa3380691c3e699924fa934f39275';
const fixtures=[
  {name:'cellrune/online',cases:1496,cells:2748,formulas:1892,
    workbook:'a576920db7f6ff0d04f75b7c2c568fb8798a74f2a586a83da8cebc07c89d0161',
    observations:'f828ea19ac374fb6709c22909acae9cafac9e0c85390c4997c4cc7a418794965'},
  {name:'cellrune/desktop-2021',cases:1496,cells:2674,formulas:1892,
    workbook:'9e923cb70d2c056a59f5fc2505f789ab8f2497e8f99a470da53b92a913f6b0b7',
    observations:'31f096dbf323630c01c00734f4be376781f787f28b7d520fe38a4098299422f4'},
  {name:'apache-poi/formula-eval-test-data',cases:1295,cells:1295,formulas:1295,
    workbook:'01b21647d53501e8ec10f4eb522945d41ea3c8d1fdd57f8b0142ec34884c33eb'},
  {name:'apache-poi/matrix-formula-eval-test-data',cases:36,cells:266,formulas:36,
    workbook:'12f1dcef889c20fe54a09857790ba9803a7b061cc9fc5b85d0038cd6c86faa79'},
];
async function source(name,digest){
  const file=path.join(folder,name);
  if(!fs.existsSync(file)&&process.argv.includes('--download')){
    const data=await download('https://raw.githubusercontent.com/emulette/cellrune/'+revision+'/conformance/'+name);
    assert.equal(sha(data),digest,name);
    fs.mkdirSync(path.dirname(file),{recursive:true});
    fs.writeFileSync(file,data,{flag:'wx'});
  }
  const data=fs.readFileSync(file);
  assert.equal(sha(data),digest,name);
  return data;
}
function check({bytes,expected,verbose}){
  const cases=[],notes=[];
  // Compare the wire names at the same addresses. Both importers could
  // otherwise drop a required _xlfn. prefix and still compute the result.
  function tags(f){
    const clean=f.textContent.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'/g,'');
    return [...clean.matchAll(/\b(?:_xlfn\.(?:_xlws\.)?|_xleta\.)[a-z0-9_.]+/gi)].map(m=>m[0].toUpperCase());
  }
  const matches=(a,b)=>a&&b&&a[0]===b[0]&&(a[0]===1?
    Math.abs(+a[1]-b[1])<=1e-9*Math.max(1,Math.abs(a[1]),Math.abs(b[1])):a[1]===b[1]);
  function expectedValue(type,v,rich){
    if(type==='e')return [16,rich?.resolved_error||v];
    if(type==='b')return [4,/^(true|1)$/i.test(v)?'TRUE':'FALSE'];
    if(type==='str')return [2,readExcelString(v)];
    if((!type||type==='n')&&v!==''&&Number.isFinite(+v))return [1,v];
    throw Error('Missing or unknown saved type '+type);
  }
  const id=address=>address.slice(address.lastIndexOf('!')+1);
  function open(data,initial){
    const files=unpackWorkbook(data),wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml');
    let formulas=0;
    const prefixes=new Map();
    for(const [i,tab] of descendants(wb,'sheet').entries()){
      const sheet=attr(tab,'name'),path=rels.get(tab.getAttributeNS(nsRel,'id')).target;
      const xml=xmlPart(files,path),cells=new Map(descendants(xml,'c').map(c=>[attr(c,'r'),c]));
      const children=new Set();
      for(const [address,c] of cells){
        const f=child(c,'f');
        if(!f)continue;
        const wire=tags(f);
        if(wire.length)prefixes.set(i+'!'+address,wire);
        const span=attr(f,'t')==='array'&&attr(f,'ref')||address;
        const [l,t,r,d]=rangeOf(span);
        const items=[];
        areaRange([l,t,r,d],(x,y)=>{
          const key=ref(x,y);
          if(key!==address)children.add(key);
          if(initial&&!expected){
            const cell=cells.get(key),v=cell&&child(cell,'v');
            if(!v)throw Error('Missing saved value at '+key);
            items.push({key,value:expectedValue(attr(cell,'t'),v.textContent)});
          }
        });
        if(initial&&!expected)cases.push({i,address,width:r-l+1,height:d-t+1,items});
        formulas++;
        child(c,'v')?.remove();c.removeAttribute('t');c.removeAttribute('vm');
      }
      for(const key of children){
        const c=cells.get(key);
        if(c&&!child(c,'f'))c.remove();
      }
      if(initial&&expected)for(const record of expected){
        if(!record.address.startsWith(sheet+'!'))continue;
        const address=id(record.address);
        if(!child(cells.get(address),'f'))throw Error('No formula at '+address);
        const items=(record.result?.cells||[record]).map(c=>({
          key:id(c.address),value:expectedValue(c.cache_type,c.cache_value,c.rich_error)
        }));
        cases.push({i,address,width:record.result?.columns||1,height:record.result?.rows||1,items});
      }
      savePart(files,path,xml);
    }
    const source=fromExcel(Codec.zipSync(files,{level:1}),'Functions');
    // Regional settings are properties of the host, not stored in an XLSX.
    if(expected)source.region='ko-KR';
    loadBook(source);
    return {formulas,prefixes,observed:cases.map(({i,address,items})=>{
      const [x,y]=position(address);
      const source=model.getCellContent(i,y+1,x+1),info=model.getCellArrayStructure(i,y+1,x+1);
      const [width,height]=info.DynamicAnchor||info.ArrayAnchor||[1,1];
      return {source,width,height,values:items.map(({key})=>{
        const [x,y]=position(key),c=model.getCell(i,y+1,x+1);
        return c?[c.type,c.text]:null;
      })};
    })};
  }
  const before=open(fromBase64(bytes),true);
  const after=open(excelBytes(),false);
  let prefixed=0,preserved=0;
  for(const [key,names] of before.prefixes){
    prefixed+=names.length;
    const seen=[...after.prefixes.get(key)||[]];
    for(const name of names){
      const found=seen.indexOf(name);
      if(found>=0){preserved++;seen.splice(found,1)}
      else if(verbose)notes.push(['prefix',key,name]);
    }
  }
  const result={prefixed,preserved,cases:cases.length,cells:0,formulas:before.formulas,saved:after.formulas,
    matched:0,matchedCells:0,live:0,stable:0,spills:0,shapes:0,expectedErrors:0,matchedErrors:0,
    expectedName:0,matchedName:0};
  for(const [n,t] of cases.entries()){
    const a=before.observed[n],b=after.observed[n];
    const shape=a.width===t.width&&a.height===t.height;
    if(t.width*t.height>1)result.spills++;
    if(shape)result.shapes++;
    const live=a.source.startsWith('=')&&b.source.startsWith('=');
    if(live)result.live++;
    const stable=live&&a.width===b.width&&a.height===b.height&&a.values.every((v,j)=>matches(v,b.values[j]));
    if(stable)result.stable++;
    let ok=live&&shape;
    for(const [j,{key,value}] of t.items.entries()){
      result.cells++;
      const hit=matches(a.values[j],value);
      if(value[0]===16){
        result.expectedErrors++;
        if(hit)result.matchedErrors++;
        if(value[1]==='#NAME?'){
          result.expectedName++;
          if(hit)result.matchedName++;
        }
      }
      if(hit)result.matchedCells++;else ok=false;
      if(verbose&&(!hit||!matches(a.values[j],b.values[j])||j===0&&(!shape||!live||!stable)))
        notes.push([book.sheets[t.i].name+'!'+key,value,a.values[j],b.values[j],stable?'':'changed',a.source.slice(0,120)]);
    }
    if(ok)result.matched++;
  }
  return {result,notes};
}

(async()=>{
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  const report={revision,app:sha(fs.readFileSync(app)),wasm:sha(fs.readFileSync(path.join(root,'khartoum/engine.wasm'))),
    chromium:browser.version(),results:[]};
  const verbose=process.argv.includes('--verbose');
  try{
    for(const {name,workbook,observations,cases,cells,formulas} of fixtures){
      const expected=observations?JSON.parse(await source(name+'/observations.json',observations)).cases:null;
      if(expected)assert(expected.length===cases&&expected.every(c=>c.cache_status==='semantic'));
      const bytes=await source(name+(expected?'/formula-oracle.xlsx':'/workbook.xlsx'),workbook);
      const page=await browser.newPage({offline:true}),errors=[];
      page.on('pageerror',error=>errors.push(error.message));
      try{
        await page.goto(pathToFileURL(app).href,{timeout:60000});
        await page.waitForFunction(()=>window.khartoumReady);
        const {result,notes}=await page.evaluate(check,{bytes:bytes.toString('base64'),expected,verbose});
        assert.deepEqual(errors,[]);
        assert.deepEqual([result.cases,result.cells,result.formulas],[cases,cells,formulas]);
        console.log(name,JSON.stringify(result));
        if(verbose)for(const note of notes)console.log(JSON.stringify(note));
        report.results.push({name,workbook,observations,...result});
      }finally{await page.context().close()}
    }
  }finally{await browser.close()}
  assert.equal(report.app,sha(fs.readFileSync(app)),'Application changed during checks');
  for(const r of report.results){
    assert.equal(r.prefixed,r.preserved,r.name+' Excel function prefixes');
    assert.equal(r.saved,r.formulas,r.name+' formula count');
    assert.equal(r.live,r.cases,r.name+' formula presence');
    assert.equal(r.stable,r.cases,r.name+' changed after XLSX round trip');
  }
  if(process.argv.includes('--receipt'))fs.writeFileSync(path.resolve(__dirname,'../results/functions.json'),JSON.stringify(report,null,2)+'\n');
})().catch(error=>{console.error(error);process.exitCode=1});
