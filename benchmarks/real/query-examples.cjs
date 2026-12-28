// Public chapter examples. Only the archive paths, hashes and counts
// are retained. Unsupported queries must never start external connections.
'use strict';
const assert=require('node:assert/strict'),path=require('node:path');
const {unzipSync}=require('../../khartoum/web/node_modules/fflate');
const {root,sha,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.QUERY_FILES||path.join(root,'benchmarks/.out/queries'));
const base='https://raw.githubusercontent.com/Apress/power-query-for-power-bi-excel/23c7846b6ec08d98f9ec42b089663fd6e8acc401/';
const archives={
  'Ch3Source.zip':'d0afe9ffb25408cfebc0b098af3d2776ab85d3a305b20967f8b64cfa1e59de5d',
  'Ch5Source.zip':'3f81fb3da94a2c0b1e1285d7e94571f96f932a0027e823631ad67afb2ec237e0',
  'Ch6Source.zip':'80705fa08e06dd77ae20add6f975827207e2b4db421f7bfcf8152faa563b3871',
  'Ch7Source.zip':'fb5763dbc4e108a4d9c1e6d272d38b9653c79810b328b4558fc6e4a047d382f0',
  'Ch8Source.zip':'9e5062ccc85d836d51ce7f5237e45fb342734faff249617aaa9d45e7081f4f1d',
};
const examples=[
  ['Ch3Source2','78dab33f5505e60f10a1b810639d46863ad73edbfaa8ac2a004c8561864b6427',2,2,0,0,'Demos/UnPivot.xlsx'],
  ['Ch5Source1','19f3e7f3a237f8f7e7ac1458abb23167d6b81b3776e873f957d793a4dc8ea3dc',6,6,0,0,'Demos/Aggregation.xlsx'],
  ['Ch5Source2','39163852b4909b0e27e0afc2ea0daaeeae6154c37d216b0f27fb588e3f218cb0',4,3,0,0,'Demos/Demos.xlsx'],
  ['Ch5Source3','52cca94914464c20a0c9c05e144f79b7bb5694a34c0b655e5570697baf0829f8',1,1,0,0,'Demos/Excel table.xlsx'],
  ['Ch5Source4','42c84d9580cb2453e13e1e827e9ddaa478f32b48e91bb6ef6508f32b921cb816',4,4,0,0,'Demos/Filtering.xlsx'],
  ['Ch5Source5','79cb9fa35408a93f8b2cc213e5564e84a50c24befebdce215efeecd2a4a096bb',8,2,0,0,'Demos/Functions.xlsx'],
  ['Ch5Source6','4df751650bcf7107f6a35df5a7ece5790444a90df3bc2d082202b6c54197b46d',3,0,0,0,'Demos/Keys.xlsx'],
  ['Ch5Source7','78bf0c1a3f10e4693a58f37881c5569d21eabcc08227a964116af3650ff8a277',6,0,0,0,'Demos/QueryFolding.xlsx'],
  ['Ch5Source8','d0cec6fdbb2c34176b171a7be0d27dc9dcdfac9bc5bea16735858cefd5dc0ff1',2,0,0,0,'Demos/SelectionProjection.xlsx'],
  ['Ch6Source1','8a3ae14cd010263c5bb2f6f76e518eddefd0e69037b7cb79f0d19a07517ebca4',10,10,0,0,'Demos/Append.xlsx'],
  ['Ch6Source2','94d95413ad211b0cec791648d7e689c8c87f4b37d33ef4f8f0489327a8601773',7,1,0,0,'Demos/Privacy.xlsx'],
  ['Ch6Source3','a769176ecf096186ad217948fa16793f9fe5be16ce9bf2f7bdf5ef668fad4991',3,3,0,0,'Demos/ReferencingAndParameterising.xlsx'],
  ['Ch7Source1','e33b36d27ec7c8ec1dc377ce252a003874425f793ee4980d33c8a23f432c7c05',2,0,0,0,'Demos/SharedQuery.xlsx'],
  ['Ch8Source1','e1c49dd2165c7049816781172a998f1e5adc43aa95b8df2a5e9c024071d9b469',4,4,4,54,'Demos/Calculations.xlsx'],
  ['Ch8Source2','816f1475eee7952124b0444d971af3980fc5b13f26d7beb170e5af5e8d889dd9',7,6,4,1861,'Demos/Tables.xlsx'],
  ['Ch8Source3','91944eef84290f5e2979ffb3556b694dbc44433e5027c42bd4a9a56dfe5d2b31',3,0,0,0,'Demos/Web.xlsx'],
];
const parts=new Map();
async function get(name){
  const zip=name.slice(0,-1)+'.zip',entry=examples.find(row=>row[0]===name).at(-1);
  if(!parts.has(zip)){
    const data=await download(base+zip);assert.equal(sha(data),archives[zip]);
    parts.set(zip,unzipSync(data,{filter:f=>f.name.endsWith('.xlsx')&&f.originalSize<=1048576}));
  }
  return Buffer.from(parts.get(zip)[entry]);
}
async function check({encoded,verbose,saveNative,picked}){
  let stable=true,reopened=0,matched=0,cells=0,plans=0,tables=0,definitions=0,outputs=0;
  let moved=0,movedRows=0,native=0,nativeTables=0,nativeMatches=0,excel;
  const issues=[];
  const bytes=fromBase64(encoded),files=unpackWorkbook(bytes),rels=relationships(files,'xl/workbook.xml');
  for(const rel of rels.values())if(rel.type==='customXml'&&!rel.external){
    const part=queryPartXML(files[rel.target]);
    if(part?.localName==='DataMashup')definitions+=readQuerySection(querySectionStream(part)).length;
  }
  const original=new Map(),references=new Map(),programs=[];
  function sameCell(a,b){
    if(a===b)return true;
    if(!/^[dtn]/.test(a)||!/^[dtn]/.test(b))return false;
    // Open XML stores dates and clock times as numbers. Number formats can
    // be different or absent on otherwise identical Excel output cells.
    const l=Number(a.slice(1)),r=Number(b.slice(1));
    return Math.abs(l-r)<1e-11*Math.max(1,Math.abs(l),Math.abs(r));
  }
  function sameFrame(a,b){
    return a&&b&&a.cells.length===b.cells.length&&JSON.stringify(a.columns)===JSON.stringify(b.columns)&&
      a.cells.every((v,i)=>sameCell(v,b.cells[i]));
  }
  // Score saved coordinates first. When order differs, require a one-to-one
  // match for complete rows including duplicates. Floating point tolerance
  // is not transitive, so sorting numeric strings or greedy pairing can give
  // the wrong answer. Bound the fallback and fail closed on large outputs.
  function sameRows(a,b){
    const keys=rows=>rows.map(row=>JSON.stringify(row)).sort();
    if(JSON.stringify(keys(a))===JSON.stringify(keys(b)))return true;
    if(a.length>256||a.length*a.length*a[0].length>250000)return false;
    const edges=a.map(row=>b.flatMap((other,i)=>row.every((v,j)=>sameCell(v,other[j]))?[i]:[]));
    const pairs=Array(b.length).fill(-1);
    function match(i,seen){
      for(const j of edges[i]){
        if(seen.has(j))continue;
        seen.add(j);
        if(pairs[j]<0||match(pairs[j],seen)){pairs[j]=i;return true}
      }
      return false;
    }
    return a.every((_,i)=>match(i,new Set()));
  }
  function positions(saved,frame,first){
    if(sameFrame(saved,frame))return saved.cells.length;
    if(saved.cells.length!==frame.cells.length||JSON.stringify(saved.columns)!==JSON.stringify(frame.columns))return -1;
    const a=transformRows(saved),b=transformRows(frame);
    if(!sameRows(a,b))return -1;
    const changed=a.filter((row,i)=>row.some((v,j)=>!sameCell(v,b[i][j]))).length;
    const hits=saved.cells.filter((v,i)=>sameCell(v,frame.cells[i])).length;
    if(first){moved+=saved.cells.length-hits;movedRows+=changed}
    return hits;
  }
  // A separate opt-in suite supplies pinned local files by basename. Preview
  // and reconnect every available output, then reload serialized snapshots.
  // Only the test harness automatically accepts a reviewed connection.
  async function reconnect(){
    const pending=pendingQueryFiles.get(book);
    if(!pending||queryTableLinks().length||book.transforms?.length)throw Error('Expected disconnected file queries');
    const names=new Set(pending.waiting.map(c=>c.name)),files=new Map();
    const inputs=requestedQueryInputs(pending,names).inputs;
    const byName=new Map(picked.map(({name,bytes})=>[name,new File([fromBase64(bytes)],name)]));
    if(inputs.size!==byName.size)throw Error('Unexpected file count');
    for(const [key,[{source}]] of inputs){
      const file=byName.get(source.name);
      if(!file||!byName.delete(source.name))throw Error('Unexpected file request');
      files.set(key,file);
    }
    const preview=await previewQueryFiles(pending,names,files,new AbortController().signal);
    if(preview.results.some(r=>r.errors||r.targets.some(t=>t.problem||t.changed)))throw Error('File preview differs');
    const before=book.sheets.map(s=>JSON.stringify(s.rows));
    connectQueryFiles(preview,new Set(pending.links.map(l=>l.table)));
    if(book.sheets.some((s,i)=>before[i]!==JSON.stringify(s.rows)))throw Error('Reconnect wrote output values');
    loadBook(JSON.parse(serializeBook()));
    const inputsOnDisk=fileQueryInputs();
    if(inputsOnDisk.length!==preview.snapshots.length)throw Error('Snapshot count differs');
    const runtime=transformationSession();
    for(const {record,frame} of preview.results){
      if(!sameFrame(frame,await runtime.source({kind:'connection',name:record.name})))throw Error('Snapshot replay differs');
    }
    createQueryInputTables(inputsOnDisk.map((entry,i)=>({...entry,name:'QueryInput'+(i+1)})));
    if(fileQueryInputs().length)throw Error('An external snapshot remains');
  }
  async function round(bytes,first,power=false){
    const wb=fromExcel(bytes,'Test');loadBook(wb);
    if(first&&picked)await reconnect();
    const queries=book.transforms||[];
    if(first)plans=queries.length;
    else if(plans!==queries.length){stable=false;issues.push(['plans',plans,queries.length])}
    const links=queryTableLinks();
    if(power){native=queries.length;nativeTables=links.length}
    if(first)tables=links.length;
    else if(tables!==links.length){stable=false;issues.push(['tables',tables,links.length])}
    for(const {t} of links){
      const frame=transformFromRange({kind:'range',ref:t.name+'[#All]'});
      if(first){references.set(t.queryName,frame);cells+=frame.cells.length}
      else if(!sameFrame(references.get(t.queryName),frame)){stable=false;issues.push(['relinked output',t.range])}
    }
    // Preserve the original Excel result order for the reopen check.
    const copy=first?excelBytes():null;
    if(first&&queries.length){
      const candidates=powerQueryCandidates();
      const config=powerQueryExport(candidates,new Set(candidates.filter(q=>q.ready)));
      excel=excelBytes(false,new Set(),false,config);
    }
    const runtime=transformationSession();
    for(const [index,c] of queries.entries()){
      const frame=await runtime.run(c.plan);
      if(first){
        original.set(c.name,frame);outputs+=frame.cells.length;
        const text=writeQuery(c.plan);
        const equivalent=await runtime.run(compileQueryText(text));
        if(!sameFrame(frame,equivalent)){stable=false;issues.push([index,'M'])}
        if(verbose)programs.push(text);
      }else if(!sameFrame(original.get(c.name),frame)){stable=false;issues.push([index,'round trip'])}
      const saved=references.get(c.name);
      if(!saved)continue;
      const hits=positions(saved,frame,first);
      if(hits<0){stable=false;issues.push([index,'saved output'])}
      else if(first)matched+=hits;else if(power)nativeMatches+=hits;else reopened+=hits;
    }
    if(links.length){
      await refreshQueries(book.sheets);
      for(const {t} of links){
        const updated=transformFromRange({kind:'range',ref:t.name+'[#All]'});
        if(!sameFrame(original.get(t.queryName),updated)){stable=false;issues.push(['refresh',t.range])}
      }
    }
    return copy;
  }
  const originalCopy=await round(bytes,true);
  await round(originalCopy,false);
  if(excel)await round(excel,false,true);
  const generated=excel&&saveNative?toBase64(excel):null;
  return {definitions,plans,outputs,tables,cases:cells,matched,reopened,moved,movedRows,native,nativeTables,nativeMatches,stable,issues,programs,generated};
}
function verify(name,{issues,programs,generated,...r},definitions,plans,tables,cells){
  console.log(name,r.plans+'/'+r.definitions+' plans',r.outputs+' output cells',r.matched+'/'+r.cases+' saved results',r.reopened+' on reopen',r.movedRows+' moved rows',r.native+' exported plans',r.stable?'stable':'changed');
  if(issues.length)console.log(issues);
  assert.equal(r.definitions,definitions);assert.equal(r.plans,plans);assert.equal(r.tables,tables);assert.equal(r.cases,cells);
  verifyPositions(r,name);
  if(process.env.QUERY_BOOKS_OUT&&generated){
    const fs=require('node:fs'),output=path.resolve(process.env.QUERY_BOOKS_OUT);
    fs.mkdirSync(output,{recursive:true});
    fs.writeFileSync(path.join(output,name+'.xlsx'),Buffer.from(generated,'base64'));
  }
  // Optional independent syntax validation accepts generated M text only.
  if(process.env.QUERY_SYNTAX_OUT&&programs.length){
    const fs=require('node:fs'),output=path.resolve(process.env.QUERY_SYNTAX_OUT);
    fs.mkdirSync(output,{recursive:true});
    programs.forEach((text,i)=>fs.writeFileSync(path.join(output,name+'-'+i+'.pq'),text));
  }
  return r;
}
function verifyPositions(r,name=r.name){
  // These three outputs have no explicit final sort. Require every other
  // position to match. Any additional or missing difference needs review.
  const [rows,cells]=new Map([['Ch8Source2',[2,4]],['Exercise20',[4,8]],['Exercise105',[5,10]]]).get(name)||[0,0];
  assert.equal(r.movedRows,rows,name);
  assert.equal(r.moved,cells,name);
  assert.equal(r.reopened,r.matched,name);
  assert.equal(r.matched+r.moved,r.cases,name);
  assert.equal(r.native,r.plans,name);
  assert.equal(r.nativeTables,r.tables,name);
  assert.equal(r.nativeMatches,r.matched,name);
  return true;
}
if(require.main===module)runExamples({suite:'queries',folder,examples,get,check,verify,accept:verifyPositions,
  options:{saveNative:!!process.env.QUERY_BOOKS_OUT}})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples,verifyPositions,check,verify};
