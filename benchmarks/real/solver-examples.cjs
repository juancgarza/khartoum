'use strict';
// Compare completed public Excel Solver models. Read objectives as oracles,
// remove the formula caches and reset ALL changing cells before each solve.
const path=require('node:path'),assert=require('node:assert/strict');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.SOLVER_FILES||path.join(root,'benchmarks/.out/solvers'));
const examples=[
  ['product','5f889dc42668b97c551d4390f2e626de85d110abb4e2ed5af893fa946c5fc368',[0],
    'ParsaA17/production-planning-optimization/8c002ec17d541cf32a025b5e8fdae81ef6d6a484/Production_Planning_Optimization.xlsx'],
  ['distribution-flows','8fe92af43ab383a43d2a4aaffcd2e64cf543adda6940e09c090d8c4849e313ef',[1],
    'ejw-data/linear-programming-production-scheduling/d857d2dfed3b4a5af9b935943a65d7ebd32d4307/excel/adv-distribution-goods.xlsx'],
  ['constraints','e8e4e20e078e20c868845eb56b8fca54e6471248fe924aa28b63df1b9154c04b',[0],
    'ejw-data/linear-programming-production-scheduling/d857d2dfed3b4a5af9b935943a65d7ebd32d4307/excel/constrained-linear-equations.xlsx'],
  ['distribution','6ce2f7bfaf7c650cb5588056ff95766f1c57cc298361f00d6b00a5851a47c089',[1],
    'ejw-data/linear-programming-production-scheduling/d857d2dfed3b4a5af9b935943a65d7ebd32d4307/excel/distribution-goods.xlsx'],
  ['schedule','7f1ae6ef5fe24a05936fa51ef8f4eb34f7e123995ae0e6ff5133dc8507583231',[0,1],
    'ejw-data/linear-programming-production-scheduling/d857d2dfed3b4a5af9b935943a65d7ebd32d4307/excel/production-scheduling-storage-limits.xlsx'],
  ['routes','ee74b4afbfc29bdf46c2f9b96e9c29b35bf3d36ecf13456d383f501e3078acbc',[3,4,5],
    'MaxWang0911/Transportation-Optimization-Westvaco-Advanced-Excel/74ef72ee44cf4b873c836022a5ab3115531304cc/Advanced_Excel_Transport_Model.xlsx'],
  ['transport','5db7d6c0412949de7695706d5924a99d32295d1f946149fd652fdb572cb95e15',[0],
    'yamin-qt/Transportation-Cost-Optimization-Using-Linear-Programming-in-Excel/c40bdeb4a2440ca095f199f47a823576f724389e/Transportation%20Problem.xlsx'],
  ['stale','a9c3d0562629b78fd15a23c5334f0e439e72319a56f31bd7241c4e223f5257fe',[2],
    'ManuelHumble/Optimization-and-Sensitivity-Analysis-using-Excel-Solver/43bc463b836d1f5fae0e92d6dd1dbfdea13640eb/Excel-Solver-Optimization-Project.xlsx'],
];
const get=name=>download('https://raw.githubusercontent.com/'+examples.find(row=>row[0]===name)[3]);
const indices=Object.fromEntries(examples.map(([name,,sheets])=>[name,sheets]));
async function check({encoded,indices,name}){
  const ids=indices[name],targets=[],models=[];
  let variables=0,comparisons=0,mixed=0,matched=0,reopened=0,refused=0;
  async function round(bytes,first){
    const files=unpackWorkbook(bytes),wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml');
    const tabs=descendants(wb,'sheet');
    for(const [i,tab] of tabs.entries()){
      const path=rels.get(tab.getAttributeNS(nsRel,'id')).target,xml=xmlPart(files,path);
      if(first&&ids.includes(i)&&name!=='stale'){
        const opt=descendants(wb,'definedName').find(n=>attr(n,'name')==='solver_opt'&&+attr(n,'localSheetId')===i);
        const addr=opt.textContent.split('!').at(-1).replaceAll('$','');
        const c=descendants(xml,'c').find(cell=>attr(cell,'r')===addr);
        if(!child(c,'f')||!child(c,'v'))throw Error('Missing objective or saved value');
        targets[i]=+child(c,'v').textContent;
      }
      for(const c of descendants(xml,'c'))if(child(c,'f'))child(c,'v')?.remove();
      savePart(files,path,xml);
    }
    loadBook(fromExcel(Codec.zipSync(files),'Solver checks'));
    for(const i of ids){
      switchTo(i);
      const settings=savedSolver();
      if(!first&&JSON.stringify(settings)!==models[i])throw Error(name+' lost Solver settings on tab '+i);
      if(first)models[i]=JSON.stringify(settings);
      if(name==='stale'){
        // Excel points at an empty I12 after the author moved their formula.
        // Never guess another objective, or silently overwrite the model.
        try{prepareSolver(settings)}catch(e){
          if(!/formula cell/.test(e.message))throw e;
          refused++;continue;
        }
        throw Error('Stale objective accepted');
      }
      const task=prepareSolver(settings);
      if(first){
        variables+=task.inputs.length;comparisons+=task.rows.length;
        mixed+=Number(task.task.domains.some(Boolean));
      }
      if(!solverClose(solverRead(model,task.objective),targets[i]))throw Error('Incorrect objective on load, tab '+i);
      writeCells(()=>task.inputs.forEach(({x,y})=>set(x,y,'0')));
      const result=await solverTrial(settings,new AbortController().signal);
      if(result.details.length!==task.rows.length)throw Error('Missing constraint checks');
      applySolver(result,{save:false});
      if(solverClose(solverRead(model,task.objective),targets[i])){
        if(first)matched++;else reopened++;
      }
    }
  }
  await round(fromBase64(encoded),true);await round(excelBytes(),false);
  return {cases:name==='stale'?0:ids.length,variables,comparisons,mixed,matched,reopened,refused,
    stable:matched===reopened&&refused===(name==='stale'?2:0)};
}
function verify(name,r,sheets){
  console.log(name,r.matched+'/'+r.cases,'objectives',r.reopened+' on reopen',r.variables+' decisions',r.comparisons+' comparisons',
    r.refused?'stale objective refused twice':'');
  assert.equal(r.cases,name==='stale'?0:sheets.length);
  return r;
}
if(require.main===module)runExamples({suite:'solvers',folder,examples,get,check,options:{indices},verify})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
