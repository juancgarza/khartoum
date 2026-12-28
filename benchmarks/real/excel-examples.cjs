// Shared untimed Excel compatibility checks. Load only hash-pinned files,
// clear their tested formula caches and compare live values in offline Chromium.
// No worksheet values, formulas or downloaded files go into a public receipt.
'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path');
const {createHash}=require('node:crypto');
const {pathToFileURL}=require('node:url');
const {chromium}=require('../../khartoum/web/node_modules/playwright-core');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const root=path.resolve(__dirname,'../..'),app=path.join(root,'khartoum/Khartoum.html');
async function download(url){
  const res=await fetch(url,{signal:AbortSignal.timeout(45000)});
  if(!res.ok)throw Error('Download failed from '+new URL(url).hostname+' ('+res.status+')');
  return Buffer.from(await res.arrayBuffer());
}
async function source(folder,name,digest,get,suffix='.xlsx'){
  const file=path.join(folder,name+suffix);
  if(!fs.existsSync(file)&&process.argv.includes('--download')){
    const bytes=await get(name);
    assert.equal(sha(bytes),digest,'Unexpected download for '+name);
    fs.mkdirSync(folder,{recursive:true});
    fs.writeFileSync(file,bytes,{flag:'wx'});
  }
  const bytes=fs.readFileSync(file);
  assert.equal(sha(bytes),digest,name);
  return bytes.toString('base64');
}
async function runExamples({suite,folder,examples,get,check,options,verify,accept=r=>r.matched===(r.cases??r.cells)}){
  const results=[],verbose=process.argv.includes('--verbose');
  const report={app:sha(fs.readFileSync(app)),wasm:sha(fs.readFileSync(path.join(root,'khartoum/engine.wasm'))),results};
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  try{
    for(const [name,digest,...counts] of examples){
      const encoded=await source(folder,name,digest,get);
      const inputs=typeof options==='function'?await options(name):options;
      const page=await browser.newPage({offline:true});
      try{
        const errors=[];
        page.on('pageerror',err=>errors.push(err.name));
        page.on('request',req=>{if(/^https?:/i.test(req.url()))errors.push('network')});
        await page.goto(pathToFileURL(app).href,{timeout:60000});
        const data=await page.evaluate(check,{encoded,verbose,name,...inputs});
        assert.deepEqual(errors,[],name+' offline page errors');
        results.push({name,sha256:digest,...verify(name,data,...counts)});
      }finally{await page.context().close()}
    }
  }finally{await browser.close()}
  assert.equal(report.app,sha(fs.readFileSync(app)),'Application changed during checks');
  assert(results.every(r=>r.stable&&accept(r)),'One or more '+suite+' examples differ');
  if(process.argv.includes('--receipt'))fs.writeFileSync(path.join(__dirname,'../results/'+suite+'.json'),JSON.stringify(report,null,2)+'\n');
}
function checkCells({encoded,pattern,pivots,dataTables,cubes,verbose,clock}){
  // Each public source runs on a new offline page. Reproduce the recorded
  // instant for NOW/TODAY without reusing any cached formula value.
  if(clock!==undefined)Date.now=()=>clock;
  const cases=[],issues=[],re=new RegExp(pattern,'i');
  function open(bytes,first){
    const files=unpackWorkbook(bytes),wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml');
    for(const [i,tab] of descendants(wb,'sheet').entries()){
      const path=rels.get(tab.getAttributeNS(nsRel,'id')).target,xml=xmlPart(files,path);
      const cells=new Map(descendants(xml,'c').map(c=>[attr(c,'r'),c])),shared=new Set();
      if(first)for(const [address,cell] of cells){
        const f=child(cell,'f');
        if(!f)continue;
        const group=attr(f,'si');
        if(dataTables?attr(f,'t')!=='dataTable':!re.test(f.textContent)&&!(attr(f,'t')==='shared'&&shared.has(group)))continue;
        if(attr(f,'t')==='shared')shared.add(group);
        const isArray=dataTables||attr(f,'t')==='array';
        const [l,t,r,d]=rangeOf(isArray?attr(f,'ref'):address),expected=[];
        for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
          const c=cells.get(ref(x,y)),v=c&&child(c,'v');
          if(!v)throw Error('Missing Excel cache at '+ref(x,y));
          expected.push({x,y,text:v.textContent,error:attr(c,'t')==='e',string:attr(c,'t')==='str'});
        }
        cases.push({i,l,t,width:r-l+1,height:d-t+1,expected});
      }
      // Strip every tested cache, including shared-formula followers and
      // spill children. Use the same coordinates on the re-exported file.
      for(const c of cases)if(c.i===i)for(const {x,y} of c.expected){
        const cell=cells.get(ref(x,y));
        if(cell)child(cell,'v')?.remove();
      }
      savePart(files,path,xml);
    }
    loadBook(fromExcel(Codec.zipSync(files),'Checks'));
    if(cubes&&(!model.dataModel?.measures?.length||!model.tables.flat().length))throw Error('Missing worksheet-linked cube measure.');
    if(dataTables&&model.whatIf.flat().length!==cases.length)throw Error('Lost a native Excel data table.');
    return cases.map(({i,l,t,width,height,expected})=>{
      const source=model.getCellContent(i,t+1,l+1);
      const shape=model.getCellArrayStructure(i,t+1,l+1)?.DynamicAnchor||[1,1];
      const size=shape[0]===width&&shape[1]===height;
      if(verbose&&first&&!size)issues.push({sheet:i+1,anchor:ref(l,t),shape,expected:[width,height]});
      let hits=0;
      for(const {x,y,error,string,text} of expected){
        const result=model.getCell(i,y+1,x+1);
        const ok=error?result?.type===16&&result.text===text:string?result?.type===2&&result.text===text:
          result?.type===1&&Math.abs(+result.text-Number(text))<=(clock!==undefined?1e-12:1e-9)*Math.max(1,Math.abs(+text));
        if(verbose&&!ok&&first)issues.push({sheet:i+1,cell:ref(x,y),expected:text,got:result?.text});
        if(ok)hits++;
      }
      return {source,hits,size};
    });
  }
  const a=open(fromBase64(encoded),true),reports=model.pivots.flat().length,b=open(excelBytes(),false);
  const total=rows=>rows.reduce((n,r)=>n+r.hits,0);
  return {...(pivots?{reports}:{formulas:cases.length,spills:cases.filter(c=>c.expected.length>1).length}),
    cases:cases.reduce((n,c)=>n+c.expected.length,0),expectedErrors:cases.flatMap(c=>c.expected).filter(v=>v.error).length,
    matched:total(a),reopened:total(b),
    stable:reports===model.pivots.flat().length&&a.every((v,i)=>v.source.startsWith('=')&&v.source===b[i].source&&v.size&&b[i].size&&v.hits===b[i].hits),issues};
}
function verifyCells(name,{issues,...r},count,reports){
  console.log(name,reports?reports+' pivots':'',r.matched+'/'+count,'results',r.reopened+'/'+count,'on reopen',r.stable?'stable':'changed');
  if(issues.length)console.log(JSON.stringify(issues));
  assert.equal(r.reports,reports);
  assert.equal(r.cases,count);
  return r;
}
module.exports={root,sha,download,source,runExamples,checkCells,verifyCells};
