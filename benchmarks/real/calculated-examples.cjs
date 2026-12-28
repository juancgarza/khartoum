// Untimed Contextures teaching files. Remove output values *before*
// generating group formulas from the cache fields and visible axes.
'use strict';
const assert=require('node:assert/strict');
const path=require('node:path');
const {unzipSync}=require('../../khartoum/web/node_modules/fflate');
const {root,download,runExamples,verifyCells,sha}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.CALCULATED_FILES||path.join(root,'benchmarks/.out/calculated'));
const examples=[
  ['calculatedfieldexamples','3f9460d839071423c304d4309f6334d12862edd1e4d5c675b83d056280e77395',2,340],
  ['calculatedfieldsamples','ae6d0d249f796f4d3141c12c401e195eb641f496fce8abe9595270071c23eb32',7,280],
  ['pivotcustomcalcs','989afdeb103f72f10c14fd29ac875183df5a00c2f073701ba3beb3d4d13d28d9',20,535],
  ['foodsalespivotcalcs','bfc5c767dfebe64faec17a47711879583292d0736abe8774608f68d447da2b42',1,36],
  ['pivottableshowdiff','d48e2e76a7276ea067731fc31b39c22e18fd8e1d6e363365dae9fc4d22f6ee49',18,392]
];
const zips=['7c2640fd1effa15ec463c1821c0d0b4f9d815c1a865363ce6de2fb3e3fed331d',
  '61e2ee2b7a1a33b0610fda214deee937a0b2d3ccd952c3d60b7c011591fa9906',
  '6ce9aa08f4b7522d87dacf1ae9459dfdc2ad6210c2a7ee8f2f36b4d28e57187d',
  'ad8ad4e731bad980b79bd937bef2160e9527ae2fedb520b988e7590826c90b64',
  'a97d635bdde2f6d4e819aa5c3913e7db5ee2875779fb96dffc6dbc1104c1098c'];
async function get(name){
  const zip=await download('https://contextures.com/pivotsamples/'+name+'.zip');
  assert.equal(sha(zip),zips[examples.findIndex(([n])=>n===name)]);
  return Buffer.from(unzipSync(zip)[name+'.xlsx']);
}
function check({encoded,verbose,name}){
  const cases=[],issues=[],modes=new Set();
  const close=(x,y)=>Math.abs(+x-y)<=1e-9*Math.max(1,Math.abs(+y));
  // One published food sales report has a stale price column in its Pivot
  // cache. Keep both oracles: the original Excel report must agree with
  // the old records, and a refresh must agree with the worksheet cells.
  function foodPrices(bytes,b){
    const files=unpackWorkbook(bytes),sheet=xmlPart(files,'xl/worksheets/sheet3.xml');
    const fields=descendants(xmlPart(files,'xl/pivotCache/pivotCacheDefinition1.xml'),'cacheField');
    const records=descendants(xmlPart(files,'xl/pivotCache/pivotCacheRecords1.xml'),'r');
    const cell=(row,j)=>{
      let el=row.children[j];
      if(el.localName==='x')el=child(fields[j],'sharedItems').children[+attr(el,'v')];
      return readExcelString(attr(el,'v'));
    };
    const prices=new Map(descendants(sheet,'c').filter(c=>/^K\d+$/.test(attr(c,'r')))
      .map(c=>[+attr(c,'r').slice(1),Number(child(c,'v')?.textContent)]));
    const old=new Map(),source=new Map(),add=(map,key,n)=>{
      map.set(key,(map.get(key)||0)+n);map.set(null,(map.get(null)||0)+n);
    };
    if(records.length!==485)throw Error('Unexpected sales cache.');
    for(const [k,row] of records.entries()){
      const label=b.sheets[2].rows[k+3][7].replace(/^'/,'');
      add(old,cell(row,7),+cell(row,10));
      add(source,label,prices.get(k+4));
    }
    if(!close(old.get(null),60374.12)||!close(source.get(null),60373.39))
      throw Error('The published cache or worksheet changed.');
    return {old,source};
  }
  // Also rebuild the hierarchy from source records. Compare by measure
  // and field keys. A sort can move a correct answer to another address.
  const layouts={compact:0,outline:0,tabular:0,cells:0,matched:0};
  function keyed(view){
    const result=new Map();
    for(let y=view.first[1];y<=view.range[3];y++)for(let x=view.first[0];x<=view.range[2];x++){
      const hit=pivotIntersection(view,x,y);
      if(!hit)continue;
      const id=JSON.stringify([hit.measure.caption,...hit.items.map(item=>[item.field,item.value])]);
      if(result.has(id))throw Error('Duplicate report intersection.');
      result.set(id,{x,y});
    }
    return result;
  }
  function rebuildRows(){
    const expected=new Map(cases.map(c=>[c.i+'!'+ref(c.x,c.y),c]));
    for(const [i,s] of book.sheets.entries())for(const prior of s.pivotViews||[]){
      if(prior.rowFields.length<2)continue;
      const {view,data}=buildPivotLayout(pivotOptions(prior),prior);
      if(view.reportLayout!==prior.reportLayout||view.first[0]!==prior.first[0]||view.rows.length!==prior.rows.length||
        view.cols.length!==prior.cols.length)throw Error('The refreshed row layout changed.');
      layouts[view.reportLayout]++;
      const before=keyed(prior),after=keyed(view),trial=previewModel(),idx=model.tabs.length;
      if(before.size!==after.size)throw Error('Report shape changed.');
      for(const [j,row] of data.entries())for(const [k,value] of row.entries())
        if(value)trial.setUserInput(idx,j+view.range[1]+1,k+view.range[0]+1,value);
      trial.evaluate();
      for(const [id,{x,y}] of before){
        const position=after.get(id);
        if(!position)throw Error('Missing group or measure.');
        const {text,error}=expected.get(i+'!'+ref(x,y)),a=position.x+1,b=position.y+1;
        const cell=trial.getCell(idx,b,a);
        if(!trial.getCellContent(idx,b,a).startsWith('='))throw Error('A refreshed result has no formula.');
        const ok=error?cell?.type===16&&cell.text===text:text===''?cell?.text==='':cell?.type===1&&close(cell.text,text);
        layouts.cells++;if(ok)layouts.matched++;
      }
    }
  }
  const requireFields=name.startsWith('calculatedfield');
  function rebuild(bytes,first){
    const b=fromExcel(bytes,'Teaching file');
    const amounts=first&&name==='foodsalespivotcalcs'?foodPrices(bytes,b):null;
    for(const [i,s] of b.sheets.entries())for(const v of s.pivotViews||[]){
      if(requireFields&&!v.calculated?.length)throw Error('Calculated fields missing.');
      for(let y=v.first[1];y<=v.range[3];y++)for(let x=v.first[0];x<=v.range[2];x++){
        if(!pivotIntersection(v,x,y))continue;
        const raw=s.rows[y]?.[x];
        if(first){
          const {measure,items}=pivotIntersection(v,x,y);
          modes.add(measure.show);
          const saved=(raw??'').replace(/^=/,''),error=saved.startsWith('#');
          if(!error&&!Number.isFinite(+saved))throw Error('Unexpected source result in sheet '+i+' at '+ref(x,y));
          let text=saved;
          if(amounts&&measure.field==='SalePrice'){
            const label=items[0]?.value??null;
            if(!close(amounts.old.get(label),saved))throw Error('Cached report does not match saved pivot records.');
            text=String(amounts.source.get(label));
          }
          cases.push({i,x,y,text,saved,error,calculated:v.calculated?.some(d=>d.name===measure.field)});
        }
        put(s,x,y,'');
      }
    }
    loadBook(b);
    if(first)rebuildRows();
    const reports=model.pivots.flat().length;
    change(()=>{
      for(const [i,views] of model.pivots.entries())for(const v of views){
        for(const {x,y,formula} of pivotCellFormulas(v))put(book.sheets[i],x,y,formula);
      }
    });
    const results=cases.map(({i,x,y,text,saved,error})=>{
      const cell=model.getCell(i,y+1,x+1),source=model.getCellContent(i,y+1,x+1);
      const agrees=v=>source.startsWith('=')&&(error?cell?.type===16&&cell.text===v:
        v===''?cell?.text==='':cell?.type===1&&close(cell.text,v));
      const ok=agrees(text);
      if(verbose&&!ok)issues.push({sheet:i+1,cell:ref(x,y),first});
      return {source,ok,asSaved:agrees(saved)};
    });
    return {reports,results,hits:results.filter(v=>v.ok).length};
  }
  const first=rebuild(fromBase64(encoded),true);
  const again=rebuild(excelBytes(),false);
  return {reports:first.reports,cases:cases.length,layouts,modes:[...modes].sort(),
    asSaved:first.results.filter(c=>c.asSaved).length,empty:cases.filter(c=>c.text==='').length,
    expectedErrors:cases.filter(c=>c.error).length,calculated:cases.filter(c=>c.calculated).length,issues,
    matched:first.hits,reopened:again.hits,stable:first.reports===again.reports&&
      first.results.every((v,i)=>v.source===again.results[i].source&&v.ok===again.results[i].ok)};
}
if(require.main===module)runExamples({suite:'calculated',folder,examples,get,check,
  verify:(name,data,reports,count)=>{
    const sizes={calculatedfieldexamples:[2,0,0,340],calculatedfieldsamples:[3,1,0,226],
      pivotcustomcalcs:[0,2,2,202],pivottableshowdiff:[0,3,0,36]};
    const {compact,outline,tabular,cells,matched}=data.layouts;
    assert.deepEqual([compact,outline,tabular,cells],sizes[name]||[0,0,0,0],name+' refreshed PivotTable shapes');
    assert.equal(matched,cells,name+' refreshed PivotTable results');
    if(cells)console.log(name,compact+outline+tabular,'refreshed layouts',matched+'/'+cells,'keyed results');
    assert.equal(data.asSaved,count-(name==='foodsalespivotcalcs'?4:0),'Unexpected saved result count in '+name);
    if(data.asSaved!==count)console.log(name,data.asSaved+'/'+count+' as saved. Four stale totals verified against the source.');
    return verifyCells(name,data,count,reports);
  }})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
