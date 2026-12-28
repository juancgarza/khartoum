'use strict';
require('./harness.cjs')('Guided formulas, argument previews, range pointing and draft insertion',
async({p,run,assert,go,press,menu,openFile,exportFile})=>{
  await run(()=>{
    loadBook({name:'Orders',index:0,sheets:[
      sheet('Summary',[['Section','Quantity','Unit price'],['Gallery','3','15'],['Stalls','4','30'],['Gallery','5','22']]),
      sheet("Door, O'Brien",[['Item','Paid'],['Corn','2'],['Oats','4'],['Hay','5']]),
      {...sheet('Internal',[['Private']]),hidden:true}
    ],names:[
      {name:'TicketUnits',scope:null,formula:'Summary!$B$2:$B$4'},
      {name:'TicketSecret',scope:null,hidden:true,formula:'42'},
      {name:'TicketFee',scope:1,formula:'4'},
      {name:'Net_Price',formula:'LAMBDA(qty,price,qty*price)',scope:null}
    ]});
  });
  const d=p.getByRole('dialog',{name:'Function Arguments',exact:true});
  const range=p.getByRole('dialog',{name:'Select range',exact:true});
  const result=d.locator('.arg-result'),preview=()=>d.locator('.arg-result:not([aria-busy])').innerText();
  const label=name=>d.getByLabel(name,{exact:true}),button=name=>d.getByRole('button',{name,exact:true});
  const field=name=>range.getByLabel(name,{exact:true});
  const open=async name=>{
    await press('Shift+F3');await p.fill('#functionQuery',name);
    await press('Enter');await d.waitFor();
  };
  const finish=async(name='Apply formula')=>{
    await button(name).click();await d.waitFor({state:'detached'});
  };
  const pick=async name=>{await button('Select range for '+name).click();await range.waitFor()};
  const enter=async values=>{for(const [name,v] of Object.entries(values))await label(name).fill(v)};
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-args-'+name+'.png'})};
  const get=id=>run(v=>[raw(...position(v)),valueAt(...position(v))],id);
  const state=()=>run(()=>[serializeBook(),book.index,rect(),undo.length,view.scrollLeft,view.scrollTop]);
  const point=async id=>{
    const box=await range.locator('#range-ref-'+id).boundingBox();
    assert(box,id+' must be visible');await p.mouse.move(box.x+14,box.y+13,{steps:5});
  };
  const phone={width:390,height:844},wide={width:1320,height:884};
  await go('D2');
  const first=await state();
  await open('XLOOKUP');await label('lookup').fill('"Oats"');
  await pick('lookup_array');
  assert.equal(await field('Worksheet').locator('option').count(),2);
  await field('Worksheet').selectOption('1');
  await point('A2');await p.mouse.down();await point('A4');await p.mouse.up();
  assert.equal(await field('A1 range').inputValue(),'A2:A4');await shot('range');
  await press('Enter');await range.waitFor({state:'detached'});
  const door="'Door, O''Brien'!";
  assert.equal(await label('lookup_array').inputValue(),door+'A2:A4');
  await pick('return_array');await field('Worksheet').selectOption('1');
  await press('ArrowRight');await press('ArrowDown');await press('Shift+ArrowDown');await press('Shift+ArrowDown');
  await press('Enter');await range.waitFor({state:'detached'});
  assert.equal(await label('return_array').inputValue(),door+'B2:B4');
  await label('if_not_found').fill('"No, thanks"');
  assert.equal(await preview(),'4');
  assert.deepEqual(await state(),first);
  await shot('lookup');await p.setViewportSize(phone);await shot('phone');
  await pick('lookup_array');
  assert.equal(await field('Worksheet').inputValue(),'1');
  await field('A1 range').fill('XFD1048576');
  await field('A1 range').press('Enter');
  await range.locator('#range-ref-XFD1048576').waitFor();await shot('last');
  await press('Escape');await range.waitFor({state:'detached'});
  await p.setViewportSize(wide);await finish();
  const lookup='=XLOOKUP("Oats",'+door+'A2:A4,'+door+'B2:B4,"No, thanks")';
  assert.deepEqual(await get('D2'),[lookup,'4']);
  await press('Shift+F3');await d.waitFor();
  assert.equal(await label('if_not_found').inputValue(),'"No, thanks"');
  await label('lookup').fill('"Salt"');assert.equal(await preview(),'"No, thanks"');
  await press('Escape');await d.waitFor({state:'detached'});
  assert.deepEqual(await get('D2'),[lookup,'4']);
  await press('Control+z');assert.deepEqual(await get('D2'),['','']);
  await press('Control+y');
  await go('E2');await p.keyboard.type('=ROUND(SUM');await press('Control+a');await d.waitFor();
  await label('number1').fill('TicketUnits');assert.equal(await preview(),'12');
  await finish('Insert in formula');
  assert.deepEqual(await run(()=>[edit.value,dirty,raw(4,1),document.activeElement.id]),['=ROUND(SUM(TicketUnits)',true,'','editor']);
  await p.keyboard.type('*1.1,2)');await press('Enter');
  assert.deepEqual(await get('E2'),['=ROUND(SUM(TicketUnits)*1.1,2)','13.2']);
  await press('F2');await p.keyboard.type('=COUNTIF');await press('Control+Shift+a');
  assert.deepEqual(await run(()=>[edit.value,edit.value.slice(edit.selectionStart,edit.selectionEnd)]),['=COUNTIF(range, criteria)','range']);
  await press('Escape');
  await go('E4');await p.keyboard.type('=SUM(Ticket');
  assert.deepEqual(await p.locator('#suggestions button span').allTextContents(),['TicketUnits']);
  await press('Tab');await p.keyboard.type(')');await press('Enter');
  assert.equal((await get('E4'))[1],'12');
  await go('H2');await open('SEQUENCE');await enter({rows:'3',columns:'3',start:'10',step:'5'});
  await d.locator('.result-cells').waitFor();await shot('array');
  assert.deepEqual(await d.locator('.result-cells span').allTextContents(),['10','15','20','25','30','35','40','45','50']);
  await finish();assert.equal((await get('J4'))[1],'50');
  await go('B2:B4');await open('SUM');assert.equal(await label('number1').inputValue(),'B2:B4');
  assert.equal(await preview(),'12');await finish();assert.deepEqual(await get('B5'),['=SUM(B2:B4)','12']);
  await go('G6');await open('SUMIFS');
  await enter({sum_range:'B2:B4',criteria_range1:'A2:A4',criteria1:'"Gallery"'});
  assert.equal(await preview(),'8');await button('Add argument').click();
  await enter({criteria_range2:'C2:C4',criteria2:'">20"'});assert.equal(await preview(),'5');await shot('pairs');
  await button('Remove last').click();assert.equal(await preview(),'8');await finish();
  assert.deepEqual(await get('G6'),['=SUMIFS(B2:B4,A2:A4,"Gallery")','8']);
  await go('G7');await open('NET_PRICE');await enter({qty:'B3',price:'C3'});
  assert.equal(await preview(),'120');await finish();
  await go('G8');await open('IF');await enter({logical_test:'TRUE',value_if_true:'8',value_if_false:'1/0'});
  assert.equal(await preview(),'8');assert.equal(await d.locator('.arg-value').last().innerText(),'#DIV/0!');
  await label('value_if_true').fill('G8');
  assert.match(await preview(),/#CYCLE!/);await press('Escape');
  assert.deepEqual(await get('G8'),['','']);
  await go('G9');await open('LET');
  await enter({name1:'seats',value1:'SUM(B2:B4)'});
  await label('calculation').focus();await press('Shift+F3');
  await p.fill('#functionQuery','ROUND');await press('Enter');
  const child=p.locator('.argument-panel[open]').nth(1);
  await child.getByLabel('number',{exact:true}).fill('seats*1.23');
  await child.getByLabel('num_digits',{exact:true}).fill('1');
  assert.equal(await child.locator('.arg-result:not([aria-busy])').innerText(),'14.8');
  await shot('nested');await child.getByRole('button',{name:'Insert in formula'}).click();
  await child.waitFor({state:'detached'});
  assert.equal(await label('calculation').inputValue(),'ROUND(seats*1.23,1)');
  assert.equal(await preview(),'14.8');
  assert.deepEqual(await d.locator('.arg-value').allTextContents(),['','12','14.8']);
  await button('Add argument').click();
  await enter({name2:'scale',value2:'seats/10',calculation:'ROUND(scale,1)'});
  assert.equal(await preview(),'1.2');await finish();
  assert.deepEqual(await get('G9'),['=LET(seats,SUM(B2:B4),scale,seats/10,ROUND(scale,1))','1.2']);
  await go('G10');await p.keyboard.type('=IF(FALSE,9,)');await press('Enter');
  await go('G10');await p.click('#fx');
  assert.equal(await label('logical_test').inputValue(),'FALSE');
  await label('value_if_true').fill('10');await finish();
  assert.deepEqual(await get('G10'),['=IF(FALSE,10,)','0']);
  await go('G11');await p.keyboard.type('=1+');
  await press('Shift+F3');await p.locator('#functionQuery').waitFor();await press('Escape');
  await p.waitForFunction(()=>document.activeElement===edit);
  assert.deepEqual(await run(()=>[edit.value,edit.selectionStart,raw(6,10)]),['=1+',3,'']);
  await p.keyboard.type('SUM(');await p.click('#fx');await label('number1').fill('B2:B4');
  await finish('Insert in formula');await press('Enter');
  assert.deepEqual(await get('G11'),['=1+SUM(B2:B4)','13']);
  await go('G12');await menu('Formulas');
  await p.fill('#functionQuery','AVERAGE');await p.click('#functionBuild');
  await label('value1').fill('B2:B4');await finish('Edit in formula bar');
  await p.waitForFunction(()=>document.activeElement===bar);
  assert.equal(await p.locator('#formula').inputValue(),'=AVERAGE(B2:B4)');
  await press('Enter');assert.equal((await get('G12'))[1],'4');
  await go('G13');await run(()=>toggleR1C1());await open('SUM');
  await pick('number1');await field('A1 range').fill('B2:B4');
  await range.getByRole('button',{name:'Use range'}).click();await range.waitFor({state:'detached'});
  assert.deepEqual(await label('number1').evaluate(el=>[el.value,document.activeElement===el]),['R[-11]C[-5]:R[-9]C[-5]',true]);
  await press('F4');assert.equal(await label('number1').inputValue(),'R2C2:R4C2');
  assert.equal(await preview(),'12');await finish();
  assert.deepEqual(await get('G13'),['=SUM($B$2:$B$4)','12']);await run(()=>toggleR1C1());
  await go('G14');await open('IF');
  await label('logical_test').fill('TRUE');
  await label('value_if_true').fill('"Balcony');
  await press('Alt+Enter');await p.keyboard.type('Box"');
  await label('value_if_false').fill('"Other"');await press('Enter');await d.waitFor({state:'detached'});
  assert.deepEqual(await get('G14'),['=IF(TRUE,"Balcony\nBox","Other")','Balcony\nBox']);
  await go('G14');await press('Shift+F3');await d.waitFor();
  assert.equal(await label('value_if_true').inputValue(),'"Balcony\nBox"');
  await label('value_if_false').fill('""');await finish();
  assert.deepEqual(await get('G14'),['=IF(TRUE,"Balcony\nBox","")','Balcony\nBox']);
  const reference=await run(()=>{
    const text='=IF(LEFT("x,""y",1)="x",SUM((A1:A3,C1:C3),Sales[[#All],[Door, gross]],{1,2;3,4}),0)';
    const frames=functionFrames(text);
    return [frames.map(f=>f.name),frameArguments(text,frames[2]),functionCatalog().filter(item=>{
      const def=inputDefinition(item,0),names=def.inputs.map(r=>r.name);
      return !names.every(Boolean)||names.some(n=>/[,\\[\\]…]/.test(n));
    }).map(item=>item.name)];
  });
  assert.deepEqual(reference,[['IF','LEFT','SUM'],['(A1:A3,C1:C3)','Sales[[#All],[Door, gross]]','{1,2;3,4}'],[]]);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  await openFile('Guided.xlsx',bytes);await p.waitForFunction(()=>book.name==='Guided');
  assert.deepEqual(await run(()=>['D2','E2','E4','J4','G6','G7','G9','G10','G11','G12','G13','G14'].map(addr=>valueAt(...position(addr)))),
    ['4','13.2','12','50','8','120','1.2','0','13','4','12','Balcony\nBox']);

},{offline:true});
