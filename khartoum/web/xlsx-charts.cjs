const fs=require('node:fs'),os=require('node:os'),path=require('node:path'),{execFileSync}=require('node:child_process');
const {strict:assert}=require('node:assert');
const ExcelJS=require('exceljs');
require('./harness.cjs')('Excel chart interchange and static results',async({p,run,openFile,exportFile})=>{
  const tmp=fs.mkdtempSync(path.join(os.tmpdir(),'kh-charts-'));
  try{
    const filename=path.join(tmp,'Charts.xlsx'),fileName2=path.join(tmp,'values.xlsx');
    const fixture=arg=>execFileSync(process.env.PYTHON||'python3',[path.join(__dirname,'chart_fixture.py'),arg,filename],{stdio:'inherit'});
    const expected=await run(()=>{
      const s=sheet("Barn's costs",[['Month','Budget','Actual'],['1','40','42'],['2','53','55'],['4','36','-8'],['8','72','65']]);
      s.plots=plotKinds.slice(0,8).map(([kind],i)=>({...defaultPlot,kind,l:0,t:0,r:2,d:4,x:i%2*4,y:6+Math.floor(i/2)*15,
        title:'Sales & quotas <'+i+'>',palette:'Orchard',labels:true,legend:i!==1,width:420,height:252}));
      s.notes={B2:'A note beside the chart'};
      loadBook({name:'Chart test',index:0,sheets:[s]});
      return current().plots;
    });
    const data=await exportFile('Excel workbook (.xlsx)');fs.writeFileSync(filename,data);
    if(process.env.OPENPYXL)fixture('verify');
    await openFile('Charts.xlsx',data);await p.waitForFunction(()=>book.name==='Charts');
    assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
    const result=await run(()=>current().plots);
    for(const [i,plot] of result.entries()){
      if(plot.kind==='pie')expected[i].r=1;
      // Excel's drawing name is distinct from the displayed chart title.
      assert.deepEqual(plot,{...expected[i],objectName:'Chart '+(i+1)});
    }
    assert.equal(result.length,8);
    assert.equal(await run(()=>current().notes.B2),'A note beside the chart');
    await run(()=>{writeCells(()=>set(1,1,'77'))});
    assert.equal(await run(()=>plotData(current(),current().plots[0]).series[0].data[0]),77);
    if(process.env.OPENPYXL){
      fixture('make');
      await openFile('Independent.xlsx',fs.readFileSync(filename));
      await p.waitForFunction(()=>book.name==='Independent');
      assert.deepEqual(await run(()=>current().plots.map(p=>[p.kind,p.x,p.y,p.title,plotData(current(),p).categories])),[
        ['line',1,5,'Totals 0',['Hay','Feed','Shoes']],['column',1,18,'Totals 1',['Hay','Feed','Shoes']],['pie',1,31,'Totals 2',['Hay','Feed','Shoes']]
      ]);
    }
    await run(()=>{loadBook(demo());formulaLab()});
    const values=await exportFile('Excel values only (.xlsx)');fs.writeFileSync(fileName2,values);
    const wb=new ExcelJS.Workbook();await wb.xlsx.load(values);
    const lab=wb.getWorksheet('Formula lab');
    assert.equal(lab.getCell('F21').value,'Feed');
    assert.equal(lab.getCell('F20').value,20);
    wb.eachSheet(s=>s.eachRow(row=>row.eachCell(c=>assert.equal(c.formula,undefined))));
    if(process.env.KH_CALC){
      execFileSync(process.env.KH_CALC,['--convert-to','pdf','--outdir',tmp,fileName2],{timeout:30000});
      const contents=execFileSync('pdftotext',['-layout',path.join(tmp,'values.pdf'),'-'],{encoding:'utf8'});
      assert.match(contents,/29,535/);assert.match(contents,/Monthly expenses/);assert.match(contents,/Expense breakdown/);
      assert.doesNotMatch(contents,/#NAME|###|#REF!/);
      console.log('LibreOffice Calc opened all four value sheets with linked charts and legible totals');
    }
    await openFile('Flat.xlsx',values);await p.waitForFunction(()=>book.name==='Flat');
    assert.equal(await run(()=>book.sheets[3].rows[19][5]),'20');
    assert.equal(await run(()=>book.sheets[0].plots.length),2);
    assert.deepEqual(await run(()=>plotData(book.sheets[0],book.sheets[0].plots[0],true).series.map(s=>s.data[0])),[4325,4900]);
  }finally{fs.rmSync(tmp,{recursive:true,force:true})}
});
