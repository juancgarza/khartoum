'use strict';
// Offline reproduction of public Excel nonlinear Solver sheets. Clear
// formula caches and start with unit quantities or equal allocations.
// The one STOCKHISTORY workbook retains its embedded market observations.
const path=require('node:path'),assert=require('node:assert/strict');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.NONLINEAR_FILES||path.join(root,'benchmarks/.out/nonlinear'));
const examples=[
  ['inventory-constant','87c9f14138db5c0a627aefa21ad8a2c90490d710598a39b44a8b119909ce5186',[3],
    'kevinpandya814/operations-research-excel/bd107c4a2d59dd47e5bedb6ed02faa6ea41b559f/MOD_4_EOQ_Inventory/EOQ_Inventory.xlsx'],
  ['fixed-value','46eab3a3b7a62b5f8a464ea76aeed2a3b5ead20da12960f603c3a32136e9436d',[2],
    'kevinpandya814/operations-research-excel/bd107c4a2d59dd47e5bedb6ed02faa6ea41b559f/MOD_6_Transportation_Portfolio/Transportation_Portfolio.xlsx'],
  ['price-history','a28d9c35c79d99f31aca2a05ec069e1a80aac2b081769f71118839eb71e49427',[0],
    'kunalrdubey123-hub/Quantitative-Portfolio-Optimization-Risk-Analysis-Excel-/d9fcdb61a862cf88fd8d047ed500274401e93bf1/Optimized%20Portfolio%20Project%20Kunal%20Dubey.xlsx'],
  ['nonlinear-models','f7fb0b9505d9b3879bc1ba4dcf92207a97f10f9340f62eb8450984ffef06502e',[0,1,2,3,4],
    'shreyamarketing/nonlinear-optimization-excel-solver/96b83f48a7b0f0344bcd351148fdb9c3010a222f/%20Non-Linear_Optimization_Models.xlsx'],
  ['replenishment','28c89753e53128fc416e0bc03cdc557c7dc4f3c2d8f07346fe47622097709e6d',[6],
    'shatha-alsulaimani/astra-replenishment-optimization/238c3d174b1034bc7b8dc0587b83a513e1620862/ASTRA_Markets_Solution.xlsx'],
  ['asx','7df684319e07a92d9560308bfa0e05ec9630a8930153c05fbd1c2a9f3adb8b5c',[4,5,6],
    'Siddhantkohli0/asx-portfolio-optimisation/533d0a684216bda7bd6312ec4d68144734a0e129/portfolio%20optimisation%20.xlsx'],
  ['weights','49bd0e216c5954ef2bdae8665011a943f49eea819bb0085c6b074a50c1750ace',[1,2],
    'Pratik2326/Portfolio-Optimization-using-Excel-and-Python/4052d4727f40e4e01ecf392bb91ed21dcd929e23/Clean_data_Excel_solver_model.xlsx'],
  ['allocation','831c552b82c4249f54d1a854be2e050897fa00146183b29f0628bc30c1f02613',[7],
    'MonikaGundecha/Transshipment-Optimization-Model/050abba6ce51437ed08dd8fe03f5268dc2a5483c/Project_Excel.xlsx'],
  ['investment-game','9d7d4e3c688022b633485865dbab54562df1d664db1975d14792a2a86576a1c2',[0],
    'keetar6727-bit/Markowitz-portfolio-optimizer/e2186dd85001ddc87617421561bcf4456c60edc5/Investment_Game_6Assets_Final_V2.xlsx'],
  ['empty-objective','0b4e588581fb460f5f1d77815284f6ac87e2214952237935252aa70a93b94692',[0],
    'quantumderivatives/Portfolio-Modelling-Using-Excel-Solver/12f90f72abde3ba3233be6a3e18bb2bfb9d29a82/Assignment%20Data%20file%20%281%29.xlsx'],
  ['three-assets','da9eba1c2d378323da149b40478de3f9ada4955a13e37092fa96eba0723041db',[4],
    'ameliaglowala/portfolio-optimization-markowitz/004492e929c0f20d94075bf4ba3d6c2c2d0c8c2b/akcje%20-%20projekt%20-%20grupa%201%20czwartek.xlsx'],
  ['markowitz','94493008462dbbba1a7d8c5e93953f86249fa02bb077d262d83b82b815887e19',[7],
    'shaheerAzam-dev/Fama-French-3-Factor-Markowitz-Portfolio-in-Excel/d769d9250f29733934d2243507fd5e6e8228fc95/FFMarkowitzPortfolio.xlsx'],
];
const get=name=>download('https://raw.githubusercontent.com/'+examples.find(row=>row[0]===name)[3]);
const indices=Object.fromEntries(examples.map(([name,,sheets])=>[name,sheets]));
async function check({encoded,name,indices,verbose}){
  const ids=indices[name],original=[],settings=[],solved=[],errors=[];
  let cases=0,matched=0,reopened=0,improved=0,within=0,strict=0,stale=0,constant=0,variables=0,comparisons=0;
  const near=(x,y)=>Math.abs(x-y)<=1e-6*Math.max(1,Math.abs(y));
  const invalid=['fixed-value','empty-objective'].includes(name);
  async function round(bytes,first){
    const files=unpackWorkbook(bytes),wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml');
    for(const [i,tab] of descendants(wb,'sheet').entries()){
      const file=rels.get(tab.getAttributeNS(nsRel,'id')).target,xml=xmlPart(files,file);
      if(first&&!invalid&&ids.includes(i)){
        const opt=descendants(wb,'definedName').find(n=>attr(n,'name')==='solver_opt'&&+attr(n,'localSheetId')===i);
        const addr=opt.textContent.split('!').at(-1).replaceAll('$','');
        const c=descendants(xml,'c').find(cell=>attr(cell,'r')===addr);
        if(!c||!child(c,'f')||!child(c,'v'))throw Error('Missing saved objective');
        original[i]=+child(c,'v').textContent;
      }
      for(const c of descendants(xml,'c')){
        const f=child(c,'f');
        if(f&&(f.textContent||f.hasAttribute('si'))&&!/\bSTOCKHISTORY\s*\(/i.test(f.textContent))
          child(c,'v')?.remove();
      }
      savePart(files,file,xml);
    }
    loadBook(fromExcel(Codec.zipSync(files),'Solver examples'));
    for(const i of ids){
      switchTo(i);
      const config=savedSolver();
      if(config?.method!=='1')throw Error('Missing nonlinear model on tab '+i);
      if(first)settings[i]=JSON.stringify(config);
      else if(settings[i]!==JSON.stringify(config))throw Error('Model changed on reopen, tab '+i);
      if(invalid){
        try{prepareSolver(config)}catch(e){
          if(!e.message.includes('formula cell'))throw e;
          if(first)stale++;continue;
        }
        throw Error('Solver accepted a static or empty objective');
      }
      const spec=prepareSolver(config);
      if(name==='inventory-constant'){
        // The worksheet multiplies C8. Solver varies C11. Varying it
        // leaves this formula unchanged and cannot verify an optimum.
        for(const probe of ['1','910']){
          writeCells(()=>spec.inputs.forEach(({x,y})=>set(x,y,probe)));
          if(!solverClose(solverRead(model,spec.objective),original[i]))throw Error('Unexpected objective change');
        }
        if(first)constant++;
        continue;
      }
      if(first){
        cases++;variables+=spec.inputs.length;comparisons+=spec.rows.length;
        if(!near(solverRead(model,spec.objective),original[i]))throw Error('Recalculation differs on tab '+i);
      }
      const start=['nonlinear-models','replenishment'].includes(name)?1:1/spec.inputs.length;
      writeCells(()=>spec.inputs.forEach(({x,y})=>set(x,y,String(start))));
      try{
        const result=await solverTrial(config,new AbortController().signal);
        if(!result.answer.nonlinear||result.details.length!==spec.rows.length)throw Error('Incomplete candidate');
        applySolver(result,{save:false});
        const value=solverRead(model,spec.objective),expected=original[i];
        if(!first){
          if(solverClose(value,solved[i]))reopened++;
          else throw Error('Result changed on reopen');
        }else{
          solved[i]=value;
          if(near(value,expected)){
            within++;matched++;
            if(solverClose(value,expected))strict++;
          }else if((config.direction===1?1:-1)*(value-expected)>0){improved++;matched++}
          else throw Error('Feasible result below reference quality');
        }
      }catch(e){
        errors.push({sheet:i,pass:first?'open':'reopen',reason:verbose?e.message:'solve failed'});
      }
    }
  }
  await round(fromBase64(encoded),true);
  if(!errors.length)await round(excelBytes(),false);
  return {cases,matched,reopened,strict,within,improved,stale,constant,variables,comparisons,
    stable:errors.length===0&&reopened===cases,errors};
}
function verify(name,{errors,...r},sheets){
  console.log(name,r.within+' within tolerance,',r.improved+' improved,',r.reopened+' repeated,',r.stale+' stale,',r.constant+' disconnected');
  if(errors.length)console.log(errors);
  assert.equal(r.cases+r.stale+r.constant,sheets.length);
  return r;
}
if(require.main===module)runExamples({suite:'nonlinear',folder,examples,get,check,options:{indices},verify})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
