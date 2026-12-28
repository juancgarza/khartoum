'use strict';
// Contextures training files. The Range sheet records actual Excel row
// visibility. The other expected row indices are independent selections from
// the source data, not the saved result of a single-cell criterion formula.
const assert=require('node:assert/strict'),path=require('node:path');
const {unzipSync}=require('../../khartoum/web/node_modules/fflate');
const {root,sha,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.FILTER_FILES||path.join(root,'benchmarks/.out/advanced'));
const examples=[
  ['FilterAdvCriteria','bea6ef6e42514206ea1f56d3813878f719199241c4da300bbf8089c5d07072c8',123],
  ['FilterAdvCriteriaComplex','6f1362dbe680bfc68dc8eb1423f49ee8ee9f4789122c515df92d31d1ca6b2079',216]
];
const archives=['a75e39c8e7a0c43964673663b8b77f78da1ed83904be0611952f0d055b4f03c2','3ee38c9dcd9c66093d756b41ffff6cbefa4a3d3f15542d43908bc364d1baf150'];
async function get(name){
  const bytes=await download('https://www.contextures.com/'+name+'.zip');
  assert.equal(sha(bytes),archives[examples.findIndex(([k])=>k===name)]);
  return Buffer.from(unzipSync(bytes)[name+'.xlsx']);
}
function check({encoded,name,verbose}){
  const complex=name.endsWith('Complex');
  const expected=complex?{
    TopFiveStartDate:[20,22,24,25,27],TopDateRange:[13,15,16,17,18],
    'Match Data':[2,6,8,20,27],Unmatched:[3],Number:[4,14,24,26,27,28],Blank:[3,6],
    List:[2,3,6,10,12,14,18,21,23,25,26,28],ListContain:[2,3,4,6,10,11,13,14,15,16,18,19,20,21,22,26,27,28]
  }:{
    Sheet1:[5,7,9,12,13,14,15,17,19,22,29,30,31,34,35,37,38,40,41,46,47,48,50,54],
    Wildcards:[6,9],Range:[6,11,12,17,18,20,23,27],Exact:[2]
  };
  const issues=[];
  function open(bytes){
    const files=unpackWorkbook(bytes);
    for(const key of Object.keys(files))if(/^xl\/worksheets\/sheet\d+\.xml$/.test(key)){
      const xml=xmlPart(files,key);
      for(const c of descendants(xml,'c'))if(child(c,'f'))child(c,'v')?.remove();
      savePart(files,key,xml);
    }
    loadBook(fromExcel(Codec.zipSync(files),'Criteria'));
    let hits=0,cases=0,saved=0;
    const masks=[];
    for(const [sheet,selected] of Object.entries(expected)){
      const index=book.sheets.findIndex(s=>s.name===sheet);
      const options=book.sheets[index].advanced;
      if(!options?.list)throw Error('Missing list on '+sheet);
      // Two tutorial tabs supply the criterion cell without naming it.
      const criteria=options.criteria||(['Number','Blank'].includes(sheet)?'F1:F2':null);
      if(!criteria)throw Error('Missing criteria on '+sheet);
      const {data,rows,hidden}=advancedMatches({...options,criteria},index);
      const [l,t,r,d]=data.range;
      const visible=new Set(rows.map(x=>x+1));
      for(let y=t+2;y<=d+1;y++){
        const ok=visible.has(y)===selected.includes(y);
        if(!ok&&verbose)issues.push([sheet,y]);
        hits+=+ok;cases++;
      }
      if(sheet==='Range'){
        if(!options.hidden||seq(d-t).some(j=>model.filteredRows[index].has(t+j+1)===selected.includes(t+j+2)))
          throw Error('Saved Excel visibility changed.');
        saved=d-t;
      }
      masks.push([l,t,r,d,rows,hidden]);
    }
    return {masks,hits,cases,saved};
  }
  const a=open(fromBase64(encoded)),b=open(excelBytes());
  return {cases:a.cases,lists:a.masks.length,matched:a.hits,reopened:b.hits,saved:a.saved,
    stable:JSON.stringify(a)===JSON.stringify(b),issues};
}
function verify(name,{issues,...report},count){
  console.log(name,report.matched+'/'+count,'row decisions',report.reopened+'/'+count,'on reopen',report.stable?'stable':'changed');
  if(issues.length)console.log(issues);
  assert.equal(report.cases,count);return report;
}
if(require.main===module)runExamples({suite:'advanced',folder,examples,get,check,verify})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
