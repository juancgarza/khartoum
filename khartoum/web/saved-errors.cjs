'use strict';
const fs=require('node:fs'),{resolve}=require('node:path');
const {unzipSync,zipSync,strFromU8,strToU8}=require('fflate');
require('./harness.cjs')('Rich Excel errors in saved checks, malformed metadata, propagation and manual calculation',
async({p,run,openFile,assert,press,exportFile,go})=>{
  const data=fs.readFileSync(resolve(__dirname,'../examples/Standby.xlsx'));
  const save=async(name,parts)=>{
    const bytes=Buffer.from(zipSync(parts));
    await openFile(name+'.xlsx',bytes);
    await p.waitForFunction(name=>book.name===name&&importChecks.has(book),name);
    return run(()=>{
      const {checked,missing,held,changes,matched}=importChecks.get(book);
      return {checked,missing,held,changes,matched};
    });
  };
  const rich='xl/richData/rdrichvalue.xml';
  function modified(f){
    const parts=unzipSync(data);
    parts[rich]=strToU8(f(strFromU8(parts[rich])));
    return parts;
  }
  // An independent change in the rich record must fail the check even
  // though all legacy fallback values in the sheets still say #VALUE!.
  const changed=modified(s=>s.replaceAll('<v>8</v>','<v>13</v>'));
  assert.deepEqual(await save('Changed',changed),{checked:18,missing:0,held:0,changes:4,matched:14});
  const report=await run(()=>agentSession({formulas:true}).call('trace_issues',{basis:'saved'}));
  assert.equal(report.issues,4);
  assert(report.items.every(v=>v.error==='#SPILL!'&&v.kind==='Error'));
  assert.deepEqual(await run(()=>importChecks.get(book).issues.map(v=>[v.before,v.after])),Array(4).fill(['#CALC!','#SPILL!']));
  for(const [name,broken] of [['Unknown',modified(s=>s.replaceAll('<v>8</v>','<v>7734</v>'))],['Missing',unzipSync(data)]]){
    if(name==='Missing')delete broken[rich];
    assert.deepEqual(await save(name,broken),{checked:14,missing:4,held:0,changes:0,matched:14});
  }
  // Save a stale #SPILL! and a downstream #SPILL! even though the two
  // source formulas would now have valid results after recalculation.
  await run(()=>{
    const s=sheet('Held',[['3','=SEQUENCE(A1)','','=SUM(B1#)'],['','occupied']]);
    loadBook({name:'Original',index:0,sheets:[s],calculation:{...calculationDefaults,mode:'manual',onSave:false}});
    writeCells(()=>set(0,0,'1'));
  });
  const state=()=>run(()=>[valueAt(1,0),valueAt(3,0),[...(model.pendingCalculation||[])].sort()]);
  assert.deepEqual(await state(),['#SPILL!','#SPILL!',[1,3]]);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  assert.deepEqual(await save('Waiting',unzipSync(bytes)),{checked:0,missing:0,held:2,changes:0,matched:0});
  assert.deepEqual(await state(),['#SPILL!','#SPILL!',[1,3]]);
  await go('B1');await press('F9');assert.deepEqual(await state(),['1','1',[]]);
  const after=await run(()=>agentSession({}).call('check_excel',{}));
  assert.equal(after.checked,2);assert.equal(after.matched,0);
},{offline:true});
