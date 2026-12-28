// Compare two trusted offline builds, even when compiler outputs differ.
// Use the local worksheet driver for both modules. Never run HTML scripts.
'use strict';
const fs=require('node:fs'),path=require('node:path'),assert=require('node:assert/strict');
const {inflateSync}=require('node:zlib'),{createHash}=require('node:crypto');
const {compileFunction}=require('node:vm');
const root=path.resolve(__dirname,'../khartoum');
const web=file=>path.join(root,'web',file);
const digest=data=>createHash('sha256').update(data).digest('hex');

function read(file){
  const html=fs.readFileSync(file,'utf8');
  const match=pattern=>{
    const m=pattern.exec(html);
    assert(m,'Expected a Khartoum offline build');
    return Buffer.from(m[1],'base64');
  };
  const sheet=match(/new WebAssembly\.Module\(\s*Uint8Array\.from\(atob\("([A-Za-z0-9+/=]+)"\)/);
  const vault=inflateSync(match(/databaseModule\?\?=WebAssembly\.compile\(Codec\.unzlibSync\(fromBase64\("([A-Za-z0-9+/=]+)"\)/));
  return {hash:{app:digest(html),sheet:digest(sheet),vault:digest(vault)},
    sheet:new WebAssembly.Module(sheet),vault:new WebAssembly.Module(vault)};
}
function surface(module){
  const shape=fields=>fields.map(({name,kind,module})=>[name,kind,module]).sort();
  return {imports:shape(WebAssembly.Module.imports(module)),exports:shape(WebAssembly.Module.exports(module))};
}
const cities=['Monterrey','México','فاس'];
function worksheet(api,module){
  const engine=new WebAssembly.Instance(module,{env:{kh_sheet_request(){throw Error('Unexpected macro call')}}}).exports;
  engine.__wasm_call_ctors();
  const book=new api.BloodWorkbook(['Shows','Check']);
  const prices=[[202,5.25],[201,5.75],[202,6.25]];
  for(const [i,[sold,price]] of prices.entries()){
    const row=i+1;
    [cities[i],sold,price,'=B'+row+'*C'+row].forEach((v,j)=>book.setUserInput(0,row,j+1,String(v)));
  }
  const expressions=['=SUM(Shows!D1:D3)','=XLOOKUP("فاس",Shows!A1:A3,Shows!D1:D3)',
    '=SORT(FILTER(Shows!B1:B3,Shows!C1:C3>5.5),1,-1)','=IFERROR(1/0,"n/a")',
    '=LET(cost,Shows!C1,ROUND(cost*100,0))','=INDIRECT("!A1")','=UNIQUE(Shows!B1:B3)',
    '=TEXT(DATE(2025,2,3),"yyyy-mm-dd")'];
  expressions.forEach((v,i)=>book.setUserInput(1,1,i+1,v));
  const run=()=>book.calculate(46383.25,(input,now)=>api.runBloodWorkbook(engine,input,now));
  run();
  assert.deepEqual(expressions.map((_,i)=>book.getCell(1,1,i+1).text),
    ['3478.75','1262.5','202','n/a','525','3478.75','202','2025-02-03']);
  for(const column of [3,7])assert.equal(book.getCell(1,2,column).text,'201');
  book.setUserInput(0,1,2,'204');
  run();
  assert.equal(book.getCell(1,1,6).text,'3489.25');
  return [...api.supportedFunctions(engine)].sort();
}

function sql(builds){
  const self={};
  compileFunction(fs.readFileSync(web('db-worker.js'),'utf8')+'\nbloodSqlWorker();',['self'])(self);
  function call(module,image,op,payload){
    let answer;
    self.postMessage=data=>{answer=data};
    self.onmessage({data:{module,image,op,payload,tables:[]}});
    assert(answer&&!answer.error,answer?.error||'Missing SQL response');
    return answer;
  }
  const query=(module,image,sql,params=[])=>call(module,image,0,{sql,params}).result.rows;
  const statements=[
    {sql:'CREATE TABLE shows(id INTEGER PRIMARY KEY, city TEXT NOT NULL, sold INTEGER NOT NULL, price NUMERIC NOT NULL)'},
    {sql:'CREATE INDEX by_city ON shows(city)'},
    ...Array.from({length:1200},(_,i)=>({sql:'INSERT INTO shows VALUES(?, ?, ?, ?)',
      params:[i+1,cities[i%3],200+i%20,5.25+.5*(i%4)]}))
  ];
  for(const writer of builds){
    const start=call(writer.vault,new Uint8Array(),1,{statements}).image;
    for(const reader of builds){
      call(reader.vault,start,4,{});
      const updated=call(reader.vault,start,1,{statements:[
        {sql:'UPDATE shows SET sold=sold+? WHERE city=?',params:[2,cities[0]]},
        {sql:'DELETE FROM shows WHERE id > ?',params:[1100]}]}).image;
      call(writer.vault,updated,4,{});
      assert.deepEqual(query(writer.vault,updated,'SELECT COUNT(*), SUM(sold), SUM(price*sold) FROM shows'),[[1100,231184,1387792]]);
      assert.deepEqual(query(writer.vault,updated,'SELECT city, sold, price FROM shows WHERE id=?',[1]),[[cities[0],202,5.25]]);
      assert.deepEqual(query(reader.vault,start,'SELECT city, SUM(sold), SUM(price*sold) FROM shows GROUP BY city ORDER BY city'),
        cities.map(city=>[city,83800,503050]));
    }
  }
}
function main(reference,other=path.join(root,'Khartoum.html')){
  assert(reference,'Usage: node scripts/verify-rebuild.cjs REFERENCE.html [REBUILD.html]');
  const a=read(reference),b=read(other);
  for(const key of Object.keys(a.hash)){
    console.log(key,a.hash[key]===b.hash[key]?'same':'different',a.hash[key],b.hash[key]);
  }
  for(const key of ['sheet','vault'])assert.deepEqual(surface(a[key]),surface(b[key]));
  const api=require(web('model-node.cjs')).loadModel();
  const names=worksheet(api,a.sheet);
  assert.deepEqual(names,worksheet(api,b.sheet));
  console.log('Matched',names.length,'function names, example results, spills and recalculation.');
  sql([a,b]);
  console.log('Verified all four Vault writer and reader combinations, including edits, copy isolation and reopen.');
}
main(...process.argv.slice(2));
