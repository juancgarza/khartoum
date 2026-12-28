'use strict';
const fs=require('node:fs');
const {unzipSync}=require('fflate');
require('./harness.cjs')('PivotTable comparisons, captions, ranks, running shares and extended XLSX fields',
async({p,assert,run,go,menu,press,exportFile,openFile})=>{
  await run(()=>{
    loadBook({name:'Track',index:0,sheets:[sheet('Sales',[
      ['Region','Period','Revenue'],
      ['East','March','10'],['East','April','15'],['East','May','9'],
      ['West','March','21'],['West','April','19'],['West','May','5']
    ])]});
    createTable([0,0,2,6],'Orders');
  });
  await go('A1');await menu('Data','Pivot table…');
  const ui=p.locator('.pivot-editor');
  const get=label=>ui.getByLabel(label,{exact:true});
  const button=label=>ui.getByRole('button',{name:label,exact:true});
  const field=(label,i)=>get(label+(i===1?'':' '+i));
  await get('Row field').selectOption('1');
  await get('Column field').selectOption('0');
  for(const [i,display,caption] of [[1,'difference','Change'],[2,'percentOfRunningTotal','Progress'],[3,'rankDescending','Place']]){
    if(i!==1)await button('Add value').click();
    await field('Value field',i).selectOption('2');
    await field('Summarize by',i).selectOption('SUM');
    await field('Show as',i).selectOption(display);
    assert.equal(await field('Base field',i).inputValue(),'Period');
    await ui.locator('.pivot-caption summary').nth(i-1).click();
    await field('Value caption',i).fill(caption);
  }
  assert.equal(await get('Base item').inputValue(),'previous');
  await button('Preview').click();
  assert.equal(await ui.locator('.problem').textContent(),'');
  if(process.env.SHOTS){
    await p.screenshot({path:'/tmp/kh-pivot-compare.png'});
    await p.setViewportSize({width:390,height:844});
    assert.ok(await ui.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
    await p.screenshot({path:'/tmp/kh-pivot-compare-mobile.png'});
    await p.setViewportSize({width:1320,height:884});
  }
  await button('Create').click();
  function close(value,n){
    assert.notEqual(value,'');assert.ok(Math.abs(+value-n)<1e-12,value+' expected '+n);
  }
  async function check(){
    const grid=await run(()=>values);
    assert.deepEqual(grid[1].slice(0,4),['Period','Change','Progress','Place']);
    for(const [group,revenues] of [[0,[10,15,9]],[1,[21,19,5]],[2,[31,34,14]]]){
      const start=1+3*group;
      let sum=0;
      for(const [i,v] of revenues.entries()){
        sum+=v;
        const row=grid[i+2];
        if(i===0)assert.equal(row[start],'');
        else close(row[start],v-revenues[i-1]);
        close(row[start+1],sum/revenues.reduce((a,b)=>a+b));
        close(row[start+2],1+revenues.filter(n=>n>v).length);
      }
    }
    assert.deepEqual(await run(()=>[valueAt(1,5),valueAt(2,5),valueAt(3,5)]),['','','']);
  }
  await check();
  await run(()=>writeCells(()=>set(11,0,'=GETPIVOTDATA("Change",A1,"Period","April","Region","West")')));
  close(await run(()=>valueAt(11,0)),-2);
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Comparisons.xlsx',file);
  const xml=Buffer.from(unzipSync(file)['xl/pivotTables/pivotTable1.xml']).toString();
  assert.match(xml,/showDataAs="difference"[^>]*baseField="1" baseItem="1048828"/);
  for(const v of ['percentOfRunningTotal','rankDescending'])assert.ok(xml.includes('pivotShowAs="'+v+'"'));
  await openFile('Comparisons.xlsx',file);
  await p.waitForFunction(()=>book.name==='Comparisons');
  await go('Pivot!B4');await check();await menu('Data','Recalculate pivot values');await check();
  await menu('Data','Refresh pivot table');await check();
  await menu('Data','Edit pivot table…');
  await get('Base item').selectOption('next');
  await get('Show as 2').selectOption('percent');await get('Base item 2').selectOption('0');
  await get('Show as 3').selectOption('index');
  await button('Refresh').click();
  const changed=await run(()=>values[3].slice(1,4));
  close(changed[0],6);close(changed[1],1.5);close(changed[2],15*79/(34*34));
  await press('Control+z');await check();
  await go('Sales!C3');await run(()=>writeCells(()=>set(2,2,'9')));
  await go('Pivot!B4');
  assert.deepEqual(await run(()=>[valueAt(1,3),valueAt(3,3),valueAt(3,4)]),['-1','2','2']);
  close(await run(()=>valueAt(2,3)),19/28);
});
