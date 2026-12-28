'use strict';
const fs=require('node:fs');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Dynamic dropdowns and Excel validation formulas',async({p,run,assert,go,press,menu,click,exportFile,openFile})=>{
  await run(()=>{
    const s=sheet('Schedule',[
      ['Team','Instructor','From','To','Riders','Limit','Other'],
      ['North','Blair','09:00','11:30','5','6'],
      ['South','Indigo','12:00','15:00','5','9'],
      ['North','Casey','08:00','13:00','8','10']
    ]);
    const lookup=sheet('Lists',[['North','South'],['Blair','Indigo'],['Casey','Jordan'],['Dev','Kay']]);
    s.validations=[{range:[0,1,0,3],kind:'list',options:['North','South']}];
    s.widths={0:132,1:164,2:105,3:105,4:114,5:114};
    for(let x=0;x<7;x++)s.styles[ref(x,0)]={bg:'#55122b',color:'white',bold:true};
    loadBook({name:'Camp',index:0,sheets:[s,lookup],
      names:[{name:'North',formula:'Lists!$A$2:$A$4'},{name:'South',formula:'Lists!$B$2:$B$4'}]});
  });
  const panel=p.locator('dialog[open]').last();
  const field=name=>panel.getByLabel(name,{exact:true});
  const start=async(range,kind)=>{
    await go(range);await menu('Data','Data validation…');await field('Validation type').selectOption(kind);
  };
  const finish=async()=>{
    await panel.getByRole('button',{name:'Add rule',exact:true}).click();
    assert.equal(await panel.count(),0,await panel.count()?await panel.locator('.problem').textContent():'');
  };
  const setValue=(x,y,v)=>run(({x,y,v})=>writeCells(()=>set(x,y,v)),{x,y,v});
  const invalid=pattern=>err=>pattern.test(err.message);
  await start('B2:B4','range');await field('List source').fill('=INDIRECT($A2)');await finish();
  await start('C2:C4','time');await field('Minimum').fill('08:00');await field('Maximum').fill('5:00 PM');
  await panel.locator('summary').click();await field('Show input message when selected').check();
  await field('Input title').fill('Clinic hours');await field('Input message').fill('Choose a time between 8 and 5.');
  await finish();
  await start('D2:D4','custom');await field('Validation formula').fill('=AND(D2>C2,D2<=TIME(18,0,0))');
  await panel.locator('summary').click();await field('Error title').fill('Check schedule');
  await field('Custom error message').fill('End after start and by 6 pm.');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-validation.png'});
  await finish();
  await start('E2:E4','whole');await field('Minimum').fill('1');await field('Maximum').fill('=$F2');await finish();
  await go('C3');assert.match(await p.textContent('#stats'),/Clinic hours/);
  const list=y=>run(y=>choicesFor(validationAt(1,y),1,y),y);
  const expectedNorth=['Blair','Casey','Dev'],expectedSouth=['Indigo','Jordan','Kay'];
  assert.deepEqual(await list(1),expectedNorth);assert.deepEqual(await list(2),expectedSouth);
  await p.click('#cell-B3 .dropdown');await click('Kay');
  assert.equal(await run(()=>raw(1,2)),'Kay');
  await assert.rejects(setValue(1,2,'Blair'),invalid(/Invalid value/));
  await run(()=>writeCells(()=>{set(1,2,'Blair');set(0,2,'North')}));
  assert.equal(await run(()=>raw(1,2)),'Blair');
  await press('Control+z');assert.deepEqual(await list(2),expectedSouth);
  await assert.rejects(run(()=>{select(0,1);pasteExternal('South\tDev')}),/Invalid value/);
  assert.deepEqual(await run(()=>[raw(0,1),raw(1,1)]),['North','Blair']);
  await run(()=>{select(0,1);pasteExternal('South\tJordan')});
  assert.deepEqual(await run(()=>[raw(0,1),raw(1,1)]),['South','Jordan']);await press('Control+z');
  await assert.rejects(setValue(2,1,'07:59'),/Invalid value/);await setValue(2,1,'08:30');
  await assert.rejects(setValue(3,1,'08:00'),/Check schedule.*End after/);
  await assert.rejects(setValue(3,3,'19:30'),/Check schedule/);
  await setValue(3,3,'=C4+TIME(1,0,0)');
  await assert.rejects(setValue(4,1,'7'),/Invalid value/);
  await setValue(4,2,'7');await assert.rejects(setValue(4,1,'3.5'),/Invalid value/);
  assert.equal(await run(()=>stageMacro('SET B2 Kay\nSET A2 South').count),2);
  await assert.rejects(run(()=>stageMacro('SET B3 Dev')),/Invalid value/);
  await setValue(5,1,'1');await menu('Data','Circle invalid data');
  assert.equal(await p.locator('#cell-E2.invalid-entry').count(),1);
  await menu('Data','Clear validation circles');assert.equal(await p.locator('#cell-E2.invalid-entry').count(),0);
  await setValue(5,1,'6');
  await run(()=>{
    const s=current();
    change(()=>{
      s.validations.push({kind:'range',range:[6,1,6,3],source:'SORT(UNIQUE(Lists!$A$2:$A$4))',relative:true,extended:true});
      s.validations.push({kind:'number',range:[7,1,7,4],op:'greaterThan',first:0,alert:'warning',message:'Expected a positive value.'});
      s.validations.push({kind:'any',range:[8,1,8,3],prompt:'Type anything',showPrompt:true});
      s.validations.push({kind:'range',range:[9,1,9,2],source:'Lists!B2:B4',hideDropdown:true,alert:'off'});
    },true);
  });
  const choice=()=>run(()=>choicesFor(validationAt(6,1),6,1));
  assert.deepEqual(await choice(),expectedNorth);
  p.once('dialog',d=>d.dismiss());await assert.rejects(setValue(7,1,'-1'),/cancelled/i);
  p.once('dialog',d=>d.accept());await setValue(7,1,'-2');
  assert.equal(await p.locator('#cell-J2 .dropdown').count(),0);
  await setValue(9,1,'Any');
  const bytes=await exportFile('Excel workbook (.xlsx)');
  const xml=strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  if(process.env.VALIDATION_FIXTURE)fs.writeFileSync(process.env.VALIDATION_FIXTURE,bytes);
  for(const tag of ['type="time"','type="custom"','errorStyle="warning"','showDropDown="1"','promptTitle="Clinic hours"',
    'Lists!$B$2:$B$4','<formula2>$F2</formula2>','<xm:sqref>G2:G4</xm:sqref>','<x14:formula1><xm:f>'])
    assert(xml.includes(tag),tag);
  await openFile('Camp reopen.xlsx',bytes);await p.waitForFunction(()=>book.name==='Camp reopen');
  assert.equal(await run(()=>current().validations.length),9);
  assert.deepEqual(await list(2),expectedSouth);assert.deepEqual(await choice(),expectedNorth);
  await assert.rejects(setValue(3,1,'07:45'),/Check schedule/);await assert.rejects(setValue(4,3,'19'),/Invalid value/);
  assert.equal(await run(()=>validationAt(6,1).extended),true);
  await run(()=>{select(0,0);shiftGrid('row',false,2)});
  assert.deepEqual(await run(()=>[validationAt(3,3).predicate,validationAt(1,3).source,validationAt(4,3).secondFormula]),
    ['AND(D4>C4,D4<=TIME(18,0,0))','INDIRECT($A4)','$F4']);
  await assert.rejects(setValue(3,3,'07:45'),/Check schedule/);
  const control=await run(()=>{
    const s=sheet('Control',[['=SEQUENCE(3)'],[],['']]);
    loadBook({name:'Control',index:0,sheets:[s]});
    const rule={kind:'range',source:'A1#',range:[1,2,1,5]};
    setValidation(rule);
    return choicesFor(rule);
  });
  assert.deepEqual(control,['1','2','3']);
});
