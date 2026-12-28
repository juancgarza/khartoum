'use strict';
const fs=require('node:fs');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Multiple category levels, repeated parents, transposed data and Excel caches',
async({p,run,go,press,menu,openFile,exportFile,assert})=>{
  await run(()=>{
    const data=[['Season','Meet','Tickets','Purses'],['Spring','A','120','45'],['','B','190','64'],['Fall','A','168','75'],['','B','208','60']];
    const transposed=data[0].map((_,i)=>data.map(row=>row[i]));
    loadBook({name:'Fixture',sheets:[sheet('By column',data),sheet('By row',transposed)],index:0});
  });
  const create=async (where,transpose=false)=>{
    await go(where);await menu('Insert','Chart…');
    const ui=p.locator('.chart-dialog');
    await ui.getByLabel('Chart title',{exact:true}).fill('Season ticket sales');
    await ui.getByLabel('Switch rows and columns').setChecked(transpose);
    await ui.getByLabel('Use headers').check();await ui.getByLabel('Use category labels').check();
    await ui.getByLabel('Category levels').selectOption('2');
    assert.equal(await ui.locator('.problem').innerText(),'');
    await ui.locator('.primary').click();
    await ui.waitFor({state:'hidden'});
  };
  const check=()=>run(()=>book.sheets.map(s=>{
    if(!s.plots?.length)return null;
    const chart=s.plots[0],d=plotData(s,chart,true);
    return [chart.categoryLevels,d.categories,d.series.map(s=>s.data)];
  }));
  const labels=['Spring / A','Spring / B','Fall / A','Fall / B'];
  const shape=[2,labels,[[120,190,168,208],[45,64,75,60]]];
  await create('A1:D5');
  assert.deepEqual(await check(),[shape,null]);
  const parents=()=>p.locator('.custom-chart .category-parent').evaluateAll(nodes=>nodes.map(n=>n.firstChild.data));
  assert.deepEqual(await parents(),['Spring','Fall']);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-categories.png'});
  await go('B1');await run(()=>shiftGrid('column',false));
  assert.equal((await check())[0][0],3);
  await press('Control+z');
  await run(()=>switchTo(1));await create('A1:E4',true);
  assert.deepEqual(await check(),[shape,shape]);
  await run(()=>change(()=>{current().plots[0].kind='bar'}));
  assert.deepEqual(await parents(),['Spring','Fall']);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-categories-bar.png'});
  const copy=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Categories.xlsx',copy);
  const files=unzipSync(copy);
  const charts=Object.keys(files).filter(k=>/^xl\/charts\/chart\d+\.xml$/.test(k)).map(k=>strFromU8(files[k]));
  assert.equal(charts.length,2);
  for(const chart of charts){
    assert.equal(chart.split('<c:multiLvlStrRef>').length,3);
    assert.equal(chart.split('<c:lvl>').length,5);
    assert.match(chart,/<c:multiLvlStrCache><c:ptCount val="4"/);
    assert.equal(chart.split('>Spring<').length,3);
  }
  assert(charts.some(c=>c.includes('$A$2:$B$5')));assert(charts.some(c=>c.includes('$B$1:$E$2')));
  await openFile('Categories.xlsx',copy);await p.waitForFunction(()=>book.name==='Categories');
  assert.deepEqual(await check(),[shape,shape]);
  await go('B1');await p.keyboard.type('April');await press('Enter');
  assert.deepEqual((await check())[1][1].slice(0,2),['April / A','April / B']);
});
