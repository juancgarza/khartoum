'use strict';
const fs=require('node:fs');
const {strFromU8,unzipSync}=require('fflate');
require('./harness.cjs')('Conditional formatting, priority and Excel extensions',async({p,run,assert,go,press,menu,exportFile,openFile})=>{
  await run(()=>{
    const s=sheet('Scores',[
      ['Location','Score','Trend','Margin','Review','Target','Band','Wins'],
      ['Austin','1','-30','18','=TODAY()+0.5','5','1','1'],
      ['Franklin','5','-10','32','=TODAY()-1','8','3','3'],
      ['Cheltenham','7','0','46','=TODAY()+1','','7','5'],
      ['York','9','10','64','=TODAY()-6','','8','7'],
      ['Dover','10','30','80','=TODAY()-7','','10','9']
    ]);
    s.widths={0:154,1:106,2:184,3:118,4:132,5:108,6:109,7:118};
    for(let x=0;x<8;x++)s.styles[ref(x,0)]={bg:'#511127',color:'#ffffff',bold:true};
    for(let y=1;y<=5;y++)s.styles[ref(4,y)]={format:'date'};
    loadBook({name:'Ratings',sheets:[s],index:0});
  });
  const form=p.locator('dialog[open]').last(),field=name=>form.getByLabel(name,{exact:true});
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-cf-'+name+'.png'})};
  const open=async(range,kind)=>{
    await go(range);await menu('Format','Conditional formatting…');
    if(kind)await field('Condition').selectOption(kind);
  };
  const save=async()=>{
    await form.locator('.primary').click();
    assert.equal(await form.count(),0,await form.count()?await form.locator('.problem').textContent():'');
  };
  const setColor=(name,value)=>field(name).evaluate((el,v)=>{
    el.value=v;el.dispatchEvent(new Event('input',{bubbles:true}));
  },value);
  const symbol=async addr=>p.locator('#cell-'+addr+' .rule-icon').evaluate(el=>[el.dataset.family,+el.dataset.index]);
  const shade=addr=>p.locator('#cell-'+addr).evaluate(el=>el.style.backgroundColor);
  await open('B2:B6','IconSet');await field('Icon family').selectOption('3Arrows');
  for(const [level,source] of [[2,'=$F$2'],[3,'=$F$3']]){
    await field('Level '+level+' type').selectOption('Formula');await field('Level '+level+' value').fill(source);
  }
  await field('Level 2 comparison').selectOption('gt');
  await field('Custom icons').check();await field('Level 2 icon').selectOption('3Stars/1');
  await field('Level 3 icon').selectOption('3Flags/2');
  await shot('icons');await save();
  assert.deepEqual(await symbol('B3'),['3Arrows',0]);assert.deepEqual(await symbol('B4'),['3Stars',1]);
  await run(()=>writeCells(()=>set(5,1,'4')));
  assert.deepEqual(await symbol('B3'),['3Stars',1]);await press('Control+z');
  assert.deepEqual(await symbol('B3'),['3Arrows',0]);
  await open('C2:C6','DataBar');await field('Axis position').selectOption('middle');
  await field('Bar direction').selectOption('rightToLeft');
  await field('Border').check();await field('Gradient').check();await form.locator('summary').click();
  await field('Longest bar').fill('84');await setColor('Negative color','#ae0d42');
  await shot('bars');await save();
  await open('D2:D3','ColorScale');await field('Apply to range').fill('D2:D3, D5:D6');
  await field('Midpoint type').selectOption('Num');await field('Midpoint value').fill('40');await save();
  await open('E2:E6','TimePeriod');await field('Time period').selectOption('last7Days');await save();
  await open('G2:G6','IconSet');await field('Icon family').selectOption('5Boxes');
  await field('Reverse order').check();await field('Icon only').check();await save();
  await open('A2:A6','NotContains');await field('Value').fill('o');await save();
  await open('H2:H6','Top10');await field('Percent').check();await field('Value').fill('40');
  await field('Stop if true').check();await field('Bold').check();await form.locator('summary').click();
  await field('Number format').fill('0" wins"');await save();
  await open('H2:H6','GreaterThanOrEqual');await field('Value').fill('3');await setColor('Fill color','#fff7b1');await save();
  assert.equal(await shade('H6'),'rgb(255, 247, 177)');
  await open('H2:H6');await form.getByLabel('Lower rule priority').first().click();await press('Escape');
  const verify=async()=>{
    assert.equal(await shade('H6'),'rgb(206, 239, 226)');
    assert.equal(await p.textContent('#cell-H6'),'9 wins');
    assert.equal(await p.textContent('#cell-H4'),'5');
    assert.equal(await shade('H4'),'rgb(255, 247, 177)');
    assert.deepEqual(await symbol('B4'),['3Stars',1]);assert.deepEqual(await symbol('B6'),['3Flags',2]);
    assert.deepEqual(await symbol('G2'),['5Boxes',4]);assert.deepEqual(await symbol('G6'),['5Boxes',0]);
    assert.equal(await p.textContent('#cell-G2'),'');
    assert.equal(await shade('A5'),'');assert.notEqual(await shade('A3'),'');
    assert.equal(await shade('E4'),'');assert.notEqual(await shade('E2'),'');
    assert.notEqual(await shade('E5'),'');assert.equal(await shade('E6'),'');
    assert.equal(await shade('D4'),'');assert.notEqual(await shade('D5'),'');
    assert.deepEqual(await run(()=>ruleStats(current().rules[2]).numbers),[18,32,64,80]);
    const edges=await run(()=>[1,2,4,5].map(y=>{const el=cell(2,y).querySelector('.rule-border');return [parseFloat(el.style.left),parseFloat(el.style.width)]}));
    assert.deepEqual(edges,[[50,42],[50,14],[36,14],[8,42]]);
    assert.equal(await p.locator('#cell-C4 .rule-border').count(),0);
  };
  await verify();await shot('report');
  await press('Control+z');assert.equal(await shade('H6'),'rgb(255, 247, 177)');await press('Control+y');await verify();
  await open('A2:A6','NotErrors');await field('Italic').check();await field('Fill').uncheck();await field('Text').uncheck();await save();
  await open('D2:D6','AboveAverage');await field('Standard deviations').selectOption('1');await field('Include equal').check();await save();
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.FORMAT_FIXTURE)fs.writeFileSync(process.env.FORMAT_FIXTURE,bytes);
  const files=unzipSync(bytes),xml=strFromU8(files['xl/worksheets/sheet1.xml']);
  const id=xml.match(/<x14:id(?: [^>]*)?>([^<]+)<\/x14:id>/)?.[1];
  assert(id&&xml.includes('id="'+id+'"'));
  for(const tag of ['<x14:cfIcon', 'iconSet="5Boxes"','<x14:negativeFillColor rgb="FFAE0D42"',
    'sqref="D2:D3 D5:D6"','<xm:f>$F$2</xm:f>','type="notContainsText"','operator="notContains"','type="notContainsErrors"',
    'stdDev="1"','equalAverage="1"','timePeriod="last7Days"','percent="1"'])assert(xml.includes(tag),tag);
  await openFile('Scores again.xlsx',bytes);await p.waitForFunction(()=>book.name==='Scores again');
  assert.equal(await run(()=>current().rules.length),10);await verify();
  await run(()=>{select(0,0);shiftGrid('row',false,1)});
  assert.deepEqual(await run(()=>[current().rules[0].rule.thresholds[1].cfvo.Formula,conditionalAreas(current().rules[2]).map(selectionAddress)]),
    ['$F$3',['D3:D4','D6:D7']]);
  await p.setViewportSize({width:390,height:844});
  for(const [i,name] of [[0,'custom'],[1,'bar'],[2,'scale'],[4,'boxes'],[6,'style']]){
    await run(i=>conditionalPanel(i),i);await shot('mobile-'+name);
    assert(await form.evaluate(el=>el.scrollWidth<=el.clientWidth&&el.getBoundingClientRect().right<=innerWidth),name);
    await save();
  }
  assert.deepEqual(await symbol('B5'),['3Stars',1]);
});
