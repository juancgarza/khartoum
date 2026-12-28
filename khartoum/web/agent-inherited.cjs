'use strict';
const sample=require('./inherited-xlsx.cjs')(require('fflate'));
require('./harness.cjs')('Named styles · inherited protection and number formats in the worksheet, file worker and Excel round trip',
async({p,run,assert,exportFile,openFile})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  async function check(name,bytes){
    await openFile(name+'.xlsx',bytes);await p.waitForFunction(n=>book.name===n,name);
    const result=await run(async raw=>{
      const access=agentSession({formulas:true});
      const read=key=>access.call('read_range',{range:'Proof!'+key}).cells[0];
      const values=[read('B1').display,read('E1').display];
      let blocked=false;
      try{read('C1')}catch{blocked=true}
      const row=current(),catalog=book.cellStyles.map(d=>d.name);
      const hidden=access.call('check_rounding',{range:'Proof!A1'}).hidden;
      const file=new File([fromBase64(raw)],'Imported.xlsx');
      const replay=(tool,args)=>agentRunFiles([file],{format:'khartoum.recipe/v1',steps:[{tool,args}]},
        true,new AbortController().signal,()=>{},true);
      const good=await replay('check_cells',{checks:[{address:'Proof!D1',expected:7},{address:'Proof!B1',expected:15}]});
      const bad=await replay('read_range',{range:'Proof!C1'});
      const masked=await replay('check_rounding',{range:'Proof!A1'});
      return {blocked,values,hidden,catalog,private:concealedCell(row,2,0),enabled:editableCell(row,3,0),
        locked:!editableCell(row,4,0),good:good.totals.passed,bad:bad.totals.errors,
        suppressed:masked.files[0]?.steps?.[0]?.suppressed,reported:JSON.stringify([bad,masked])};
    },bytes.toString('base64'));
    assert(result.blocked&&result.private&&result.enabled&&result.locked,JSON.stringify(result));
    assert.deepEqual(result.values,['15.00','2.00']);
    assert.deepEqual(result.catalog,['Normal','Masked','Amount','Private','Input','Same amount']);
    assert.deepEqual([result.hidden,result.good,result.bad,result.suppressed],[1,1,1,1]);
    assert.doesNotMatch(result.reported,/91237|91242|Proof!C1/);
  }
  await check('Original',sample);
  await check('Reopened',await exportFile('Excel workbook (.xlsx)'));
},{offline:true});
