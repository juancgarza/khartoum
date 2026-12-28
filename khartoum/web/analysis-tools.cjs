'use strict';
const fs=require('node:fs'),path=require('node:path'),{execFileSync}=require('node:child_process');
require('./harness.cjs')('All 19 analysis reports, source changes and Excel export',async({p,run,assert,go,press,menu,exportFile,openFile})=>{
  const sample=[[39,6,3],[74,15,4],[49,9,9],[21,2,1],[44,8,5],[27,3,2],[51,11,6],[32,4,2]];
  await run(sample=>{
    const data=[['Return','Units','Days'],...sample.map(r=>r.map(String))];
    const rotated=data[0].map((_,j)=>data.map(row=>row[j]));
    const s=sheet("Store's data",data);s.widths={0:153};
    loadBook({name:'Research',index:0,sheets:[s,sheet('Rotated',rotated)]});
  },sample);
  await go('A1:C9');await menu('Data','Data analysis…');
  const dlg=p.locator('.analysis-panel'),get=label=>dlg.getByLabel(label,{exact:true});
  const preview=()=>dlg.getByText('Preview',{exact:true}).click();
  const take=()=>dlg.locator('.primary').click();
  await get('Analysis tool').selectOption('regression');
  await preview();
  assert.equal(await dlg.locator('.problem').textContent(),'');
  assert.match(await dlg.locator('.summary-sample').textContent(),/Regression statistics/);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-analysis.png'});
  await p.setViewportSize({width:390,height:844});
  assert.ok(await dlg.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-analysis-mobile.png'});
  await p.setViewportSize({width:1320,height:884});await take();
  assert.equal(await run(()=>current().name),'Regression');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-regression.png'});
  const base=await run(()=>[valueAt(1,5),valueAt(1,17),valueAt(1,18),valueAt(1,19)]);
  assert.ok(+base[0]>.95);
  await press('Control+z');
  assert.equal(await run(()=>book.sheets.length),2);
  await go('A1:C9');await menu('Data','Data analysis…');
  await get('Analysis tool').selectOption('regression');
  await get('Output').selectOption('here');await get('Top left cell').fill('B4');
  await take();assert.match(await dlg.locator('.problem').textContent(),/occupied/);
  await get('Top left cell').fill('E5');await take();
  assert.deepEqual(await run(()=>[valueAt(5,9),valueAt(5,21),valueAt(5,22),valueAt(5,23)]),base);
  await run(()=>writeCells(()=>set(0,1,'49')));
  assert.notEqual(await run(()=>valueAt(5,9)),base[0]);
  await press('Control+z');await press('Control+z');
  assert.equal(await run(()=>current().rows[9]?.[5]||''),'');
  const checks=await run(()=>{
    const verify=opts=>{
      const dest=makeAnalysis(opts),{test,i,errors}=previewAnalysis(dest);
      const value=(x,y)=>test.getFormattedCellValue(i,y,x);
      return [errors,value(2,6),value(2,18),value(2,19),value(2,20)];
    };
    const rotated=verify({tool:'regression',source:'Rotated!A1:I3',byRow:true});
    const reversed=verify({tool:'regression',source:'A1:C9',response:1});
    const plans=analysisDistributions.map(([kind])=>{
      const [p1,p2]=({poisson:[5,0],bernoulli:[.3,0],binomial:[6,.3]})[kind]||[0,1];
      return [kind,verify({tool:'random',count:15,distribution:kind,p1,p2,bins:'A2:B9'})[0]];
    });
    return [rotated,reversed[0],plans];
  });
  assert.deepEqual(checks[0],[[],...base]);assert.deepEqual(checks[1],[]);
  for(const [name,errors] of checks[2])assert.deepEqual(errors,[],name);
  const list=await run(()=>{
    const names={};
    for(const [tool] of analysisTools){
      const pairs=['paired','pooled','welch','fTest','zTest'],series=['histogram','smooth','average','fourier'];
      const source=pairs.includes(tool)?'A1:B9':series.includes(tool)?'A1:A9':'A1:C9';
      const dest=makeAnalysis({tool,source,firstVariance:20,secondVariance:7,periodic:true,interval:3,pareto:tool==='histogram'});
      names[tool]=book.sheets.length;
      book.sheets.push(dest);
    }
    names.inverse=book.sheets.length;
    book.sheets.push(makeAnalysis({source:'Spectrum!B5:B12',labels:false,tool:'fourier',inverse:true}));
    validateWorkbook(book);compute();render();return names;
  });
  const snapshot=()=>run(list=>{
    const data={},errors=[];
    for(const [tool,i] of Object.entries(list)){
      data[tool]={};
      for(const [id,c] of model.results[i].cells){
        const addr=ref(id%maxCols,Math.floor(id/maxCols));
        if(c.type===16)errors.push([tool,addr,c.text]);
        if(c.type===1)data[tool][addr]=+c.text;
      }
    }
    return {data,errors};
  },list);
  const state=await snapshot();assert.deepEqual(state.errors,[]);
  if(process.env.SCIPY){
    execFileSync(process.env.PYTHON||'python3',[path.join(__dirname,'analysis_oracle.py')],{
      input:JSON.stringify({sample,results:state.data}),stdio:['pipe','inherit','inherit']
    });
  }
  sample.forEach(([original],j)=>assert.ok(Math.abs(state.data.inverse['C'+(j+5)]-original)<1e-9));
  assert.deepEqual([state.data.sample.B5,state.data.sample.B6],[49,27]);
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.TOOL_XLSX)fs.writeFileSync(process.env.TOOL_XLSX,file);
  await openFile('Lab.xlsx',file);await p.waitForFunction(()=>book.name==='Lab');
  assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
  const result=await snapshot();assert.deepEqual(result.errors,[]);
  delete result.data.random;delete state.data.random;
  assert.deepEqual(result.data,state.data);
  await run(()=>writeCells(()=>set(0,2,'75')));
  const revised=await snapshot();
  assert.notEqual(revised.data.regression.B6,state.data.regression.B6);
  assert.notEqual(revised.data.fourier.C5,state.data.fourier.C5);
});
