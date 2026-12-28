'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Excel form controls, live links, grouped options and explicit macro review',
async({p,run,assert,go,menu,press,exportFile,openFile})=>{
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-form-'+name+'.png'})};
  const form=p.locator('dialog.form-controls-panel');
  const field=label=>form.getByLabel(label,{exact:true});
  const action=label=>form.getByRole('button',{name:label,exact:true});
  await run(()=>{
    const s=sheet('Tickets',[['Week','1'],['Product','1'],['Terms','FALSE'],['Price','=B1*B2*10+IF(B3,50,0)'],
      ['Grade','1'],['Tickets','4'],['Priority','2'],['Bill','=B4*B6'],['Review','0']]);
    const lists=sheet('Rate cards',[['Service','Rate'],['Lawn','28'],['Rail','55'],['Club','92'],['Link','FALSE']]);
    put(s,0,10,'=IF(\'Rate cards\'!B5,"Ready","Hold")');
    s.notes={A1:'Select a week'};s.hideGrid=true;
    loadBook({name:'Race day',index:0,sheets:[s,lists],
      macros:[{name:'Do nothing',source:'SET B9 11'},{name:'Review figures',source:'SET B9 1'}]});
  });
  await go('D1');await menu('Insert','Form controls…');
  await field('Control type').selectOption('Scroll');
  await field('Control name').fill('Week');
  await field('Linked cell').fill('B1');
  await field('Minimum').fill('1');await field('Maximum').fill('8');
  await field('Current value').fill('1');await field('Page change').fill('3');
  await field('Width').fill('224');
  await shot('scroll');
  await action('Insert control').click();
  assert.equal(await form.count(),0);
  const slider=p.getByRole('slider',{name:'Week'});
  await slider.focus();await press('PageUp');assert.equal(await run(()=>valueAt(1,0)),'4');
  await press('ArrowRight');assert.equal(await run(()=>valueAt(1,0)),'5');
  await run(()=>focusGrid());await press('Control+z');assert.equal(await run(()=>valueAt(1,0)),'4');
  await go('D3');await menu('Insert','Form controls…');
  await field('Control type').selectOption('Drop');
  await field('Control name').fill('Product');
  await field('Linked cell').fill('B2:B3');await field('Input range').fill("'Rate cards'!A2:A4");
  await action('Insert control').click();assert.match(await form.locator('.problem').textContent(),/one linked/);
  await field('Linked cell').fill('B2');
  await p.setViewportSize({width:390,height:844});await shot('phone');
  assert(await form.evaluate(x=>x.scrollWidth<=x.clientWidth+1));
  await action('Insert control').click();
  await p.setViewportSize({width:1320,height:884});
  const product=p.getByRole('combobox',{name:'Product',exact:true});
  await product.selectOption({label:'Club'});
  assert.deepEqual(await run(()=>[valueAt(1,1),valueAt(1,3)]),['3','120']);
  await run(()=>{
    const add=(kind,name,caption,x,y,width,height,state={})=>assignControl(-1,{
      kind,name,caption,x,y,width,height,dx:4,dy:4,value:0,...state});
    add('CheckBox','Terms','Include catering',3,4,180,30,{link:'B3'});
    add('GBox','Grade','Grade',3,6,220,86);
    add('Radio','Start','Standard',3,7,152,24,{group:'Grade',link:'B5',value:1});
    add('Radio','Plus','Premium',3,8,152,24,{group:'Grade',link:'B5'});
    add('Spin','Tickets','',3,10,34,48,{min:0,max:16,step:2,page:4,link:'B6'});
    add('Button','Review','Check booking',3,13,180,36,{script:'Review figures'});
    add('List','Priority','',6,0,148,94,{items:"'Rate cards'!A2:A4",link:'B7'});
    add('Label','Section','Confirmation',6,4,160,26);
    add('CheckBox','Ready','Ready to send',6,5,178,26,{link:"'Rate cards'!B5"});
    add('CheckBox','Free','Independent',6,7,180,27,{value:2});
    add('CheckBox','Calculated','Formula',6,9,180,27,{link:'B4'});
    add('CheckBox','Hidden','Omit from print',6,11,180,27,{print:false});
    $('toast').hidden=true;
  });
  const box=title=>p.getByRole('checkbox',{name:title,exact:true});
  await box('Include catering').check();assert.equal(await run(()=>valueAt(1,3)),'170');
  const option=title=>p.getByRole('radio',{name:title,exact:true});
  await option('Premium').check();assert.equal(await run(()=>valueAt(1,4)),'2');assert(!await option('Standard').isChecked());
  await p.getByRole('button',{name:'Increase Tickets'}).click();
  assert.deepEqual(await run(()=>[valueAt(1,5),valueAt(1,7)]),['6','1020']);
  await p.getByRole('listbox',{name:'Priority'}).selectOption('3');
  assert.equal(await run(()=>valueAt(1,6)),'3');
  await box('Ready to send').check();assert.equal(await run(()=>valueAt(0,10)),'Ready');
  await run(()=>focusGrid());await press('Control+z');assert.equal(await run(()=>valueAt(0,10)),'Hold');
  await press('Control+y');
  assert(await box('Independent').evaluate(el=>el.indeterminate));
  await box('Independent').click();assert(await box('Independent').isChecked());
  assert(await box('Formula').isDisabled());
  await p.getByRole('button',{name:'Check booking',exact:true}).click();
  assert.equal(await p.inputValue('#code'),'SET B9 1');assert.equal(await run(()=>raw(1,8)),'0');
  await p.click('#previewMacro');assert.equal(await run(()=>raw(1,8)),'0');
  await p.click('#confirm');assert.equal(await run(()=>raw(1,8)),'1');
  await run(()=>{$('toast').hidden=true;view.scrollTo(0,0)});await shot('sheet');
  await run(()=>{select(0,0);shiftGrid('row',false)});
  assert.deepEqual(await run(()=>[current().controls[0].y,current().controls[0].link,current().controls[1].link]),[1,'B2','B3']);
  await press('Control+z');
  await run(()=>{
    model.renameSheet(1,'Pricing');book.sheets[1].name='Pricing';refreshFormulas();compute();render();
  });
  assert.match(await run(()=>current().controls[10].link),/Pricing/);
  await run(()=>{writeCells(()=>set(1,2,'FALSE'))});
  assert(!await box('Include catering').isChecked());
  const anchors=()=>run(()=>current().controls.map(p=>[p.x,p.dx,p.y,p.dy,p.width,p.height]));
  const initial=await anchors();
  const file=await exportFile('Excel workbook (.xlsx)');
  const files=unzipSync(file);
  assert.equal(Object.keys(files).filter(x=>x.includes('/ctrlProps/')).length,14);
  const vml=strFromU8(files['xl/drawings/vmlDrawing1.vml']);
  assert.match(vml,/ObjectType="Note"/);assert.match(vml,/ObjectType="Radio"/);
  assert.doesNotMatch(vml,/FmlaMacro/);
  for(const v of Object.values(files))assert.doesNotMatch(strFromU8(v),/SET B9|Review figures|ActiveX/);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Form-controls.xlsx',file);
  await openFile('Control copy.xlsx',file);
  await p.waitForFunction(()=>book.name==='Control copy');
  assert.deepEqual(await run(()=>[current().controls.length,current().notes.A1,current().controls[7].script||'',current().controls[13].print]),
    [14,'Select a week','',false]);
  assert.equal(await run(()=>current().controls[0].width),224);
  assert.deepEqual(await anchors(),initial);
  // An Excel sheet can have narrow defaults, individually sized columns
  // and taller rows. Both the main anchor and VML fallback must agree.
  const layouts=await run(()=>{
    const s=current();
    const verify=()=>{
      const bytes=excelBytes(),copy=fromExcel(bytes,'Round trip');
      const parts=unpackWorkbook(bytes),xml=xmlPart(parts,'xl/worksheets/sheet1.xml');
      for(const node of descendants(xml,'controls'))node.remove();
      savePart(parts,'xl/worksheets/sheet1.xml',xml);
      const fallback=fromExcel(Codec.zipSync(parts),'Legacy');
      return [copy,fallback].map(book=>book.sheets[0].controls.map(p=>[p.x,p.dx,p.y,p.dy,p.width,p.height]));
    };
    change(()=>{
      s.excelGrid={defaultColWidth:8.5,defaultRowHeight:20.5};
      s.widths={4:43,7:160};s.heights={1:39,7:12};
    });
    const both=verify();historyStep(undo,redo);
    change(()=>{
      delete current().excelGrid;delete current().widths;
      set(3,22,'An auto-fitted column under the controls');
    });
    both.push(...verify());historyStep(undo,redo);return both;
  });
  for(const result of layouts)assert.deepEqual(result,initial);
  assert(await box('Ready to send').isChecked());assert(await option('Premium').isChecked());
  await product.selectOption({label:'Rail'});
  assert.deepEqual(await run(()=>[valueAt(1,1),valueAt(1,3)]),['2','80']);
  await p.getByRole('button',{name:'Check booking',exact:true}).click();
  assert.equal(await field('Control name').inputValue(),'Review');
  await action('Remove').click();
  assert.equal(await run(()=>current().controls.length),13);
  await press('Control+z');assert.equal(await run(()=>current().controls.length),14);
});
