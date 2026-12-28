'use strict';
require('./harness.cjs')('Workbook statistics, excess formats, sparse sheets and style cleanup',
 async({p,assert,run,press,menu,go})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  await run(()=>{
    const a=sheet('Saturday',[['Name','Price','Tickets','Series'],['Opera','12','7','=SEQUENCE(3)'],
      ['Regal','16','8'],['Total','=SUM(B2:B3)','=SUM(C2:C3)']]);
    a.styles={B2:{format:'currency',styleName:'Cost'},D4:{bold:true},F8:{bg:'#abcdef'},
      J12:{bg:'#ddccbb'},K8:{bold:true,locked:false},L9:{checkbox:true},XFD1048576:{bg:'#efefef'}};
    a.merges=[[0,5,3,5]];a.styles.C6={bg:'#345678'};
    a.notes={C5:'Review'};a.styles.C5={color:'#d85043'};
    a.columnStyles={15:{bold:true}};
    a.styles.P10={color:'#d85043'};
    a.validations=[{kind:'list',range:[0,6,0,6],options:['Mon','Fri']}];a.styles.A7={italic:true};
    a.hiddenRows=[13];a.styles.M14={format:'currency'};
    a.page={areas:[[0,0,3,6]]};
    const b=sheet('Sunday',[['Show','Cost'],['Regal','13']]);
    b.styles={A5000:{bold:true},B3:{bg:'#fadebc'}};
    const c=sheet('Locked',[['=Saturday!C4']]);c.protection={sheet:true};c.styles.K55={italic:true};
    const h=sheet('Archive',[['Sample']]);h.hidden='hidden';h.styles.Z8={styleName:'Past'};
    const cellStyles=[structuredClone(normalDefinition({})),
      ...['Cost','Past','Unused'].map((name,i)=>({name,groups:['NumberFormat'],format:{format:i?'general':'currency'}}))];
    loadBook({name:'Performance',index:0,sheets:[a,b,c,h],cellStyles});
    window.copiedSummary='';
    Object.defineProperty(navigator,'clipboard',{configurable:true,value:{async writeText(text){window.copiedSummary=text}}});
  });
  const stats=p.getByRole('dialog',{name:'Workbook statistics'}),perf=p.getByRole('dialog',{name:'Check performance'});
  const click=(box,name)=>box.getByRole('button',{name,exact:true}).click();
  const shot=async suffix=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-stats-'+suffix+'.png'})};
  const take=()=>run(()=>cleanupPlan().sheets.map(item=>item.addresses));
  const names=()=>run(()=>book.cellStyles.map(item=>item.name));
  assert.deepEqual(await take(),[['F8','J12','XFD1048576'],['A5000','B3'],[],[]]);
  const rows=await run(()=>Object.fromEntries(workbookCounts().rows.map(([id,...cells])=>[id,cells])));
  assert.deepEqual(rows['Last cell'],['XFD1048576',null]);
  assert.deepEqual(rows['Additional array cells'],[2,2]);
  assert.deepEqual(rows.Formulas,[3,4]);
  assert.deepEqual(rows['Cells with data'],[14,20]);
  await press('Control+End');assert.equal(await p.inputValue('#address'),'XFD1048576');
  await go('C4');await press('Control+Shift+g');await stats.waitFor();await shot('overview');
  await click(stats,'Copy counts');
  assert((await run(()=>window.copiedSummary)).includes('Formulas\t3\t4'));
  await click(stats,'Check performance…');await perf.waitFor();
  assert.match(await perf.locator('.cleanup-total').textContent(),/^3 blank-cell/);
  await click(perf,'All eligible sheets');
  const unused=perf.getByRole('checkbox',{name:'Remove 1 unused custom style',exact:true});
  await unused.check();await shot('cleanup');
  assert.match(await perf.locator('.cleanup-total').textContent(),/^5 blank-cell/);
  await click(perf,'Cancel');
  await menu('Review','Check performance…');await click(perf,'Optimize sheet');
  assert.deepEqual(await take(),[[],['A5000','B3'],[],[]]);
  assert.equal((await names()).length,4);
  await press('Control+End');assert.equal(await p.inputValue('#address'),'P13');
  await press('Control+z');await go('C4');
  await menu('Review','Workbook statistics…');await click(stats,'Check performance…');
  await click(perf,'All eligible sheets');await unused.check();await click(perf,'Optimize selected sheets');
  assert.deepEqual(await take(),[[],[],[],[]]);assert.deepEqual(await names(),['Normal','Cost','Past']);
  assert.deepEqual(await run(()=>Object.keys(current().styles).sort()),['A7','B2','C5','C6','D4','K8','L9','M14','P10']);
  assert.deepEqual(await run(()=>[valueAt(2,3),valueAt(3,3),book.sheets[2].styles.K55.italic,book.sheets[3].styles.Z8.styleName]),['15','3',true,'Past']);
  await press('Control+z');assert.equal((await names()).length,4);
  assert.equal((await take())[0].length,3);
  await run(()=>{
    const s=current();const plan=cleanupPlan();
    writeCells(()=>set(5,7,'=1+1'));
    try{applyCleanup([plan.sheets[0]],[])}catch(e){if(e.message.includes('changed')&&current()===s)return}
    throw Error('Cleanup accepted stale positions');
  });
  await p.setViewportSize({width:390,height:740});
  await press('Control+Shift+g');await stats.waitFor();
  await shot('phone');
  assert(await stats.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await click(stats,'Check performance…');await shot('phone-check');
  assert(await perf.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await press('Escape');
});
