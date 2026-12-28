'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Linked worksheet shapes, text, connectors, printing and DrawingML',
async({p,run,assert,go,menu,press,exportFile,openFile})=>{
  const shot=async label=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-shape-'+label+'.png'})};
  const form=p.locator('dialog.shape-panel'),field=label=>form.getByLabel(label,{exact:true});
  const action=label=>form.getByRole('button',{name:label,exact:true});
  const shape=i=>p.locator('#charts [data-shape="'+i+'"]');
  await run(()=>{
    const s=sheet('Enclosure',[['Seats','4'],['Receipt','=B1*10']]);
    loadBook({name:'Racing',index:0,sheets:[s,sheet('Rate card',[['Event','Derby']])]});
  });
  await go('C2');await menu('Insert','Shapes…');
  await field('Shape').selectOption('wedgeRoundRectCallout');
  await field('Shape name').fill('Score');
  await field('Linked cell').fill('=B1:B2');
  await action('Insert shape').click();
  assert.match(await form.locator('.problem').textContent(),/one linked/);
  await field('Linked cell').fill('=B2');
  assert(await field('Shape text').isDisabled());
  await field('Font size').fill('32');
  await field('Transparency').fill('10');
  await field('No outline').uncheck();await field('Line width').fill('2');
  await field('Gradient').check();
  await field('Gradient angle').fill('35');
  await form.locator('.drawing-link summary').click();
  await field('Object hyperlink').fill('file:///untrusted');
  await action('Insert shape').click();
  assert.match(await form.locator('.problem').textContent(),/hyperlink/);
  await field('Object hyperlink').fill("#'Rate card'!B1");
  await field('Link tooltip').fill('See the event');
  await form.locator('.shape-more summary').click();
  await field('Alternative text').fill('Seat revenue');
  await field('Width').fill('238');await field('Height').fill('93');
  assert.equal(await form.locator('.shape-preview .shape-text').textContent(),'40');
  await shot('edit');
  await action('Insert shape').click();
  assert.equal(await shape(0).textContent().then(t=>t.trim().slice(0,2)),'40');
  await run(()=>writeCells(()=>set(1,0,'12')));
  assert.equal(await shape(0).locator('.shape-text').textContent(),'120');
  await shape(0).focus();await press('ArrowRight');
  assert.equal(await run(()=>current().shapes[0].x),3);
  await press('ArrowLeft');
  const drag=async(locator,dx,dy)=>{
    const rect=await locator.boundingBox();
    const x=rect.x+rect.width/2,y=rect.y+rect.height/2;
    await p.mouse.move(x,y);await p.mouse.down();
    await p.mouse.move(x+dx,y+dy,{steps:4});await p.mouse.up();
  };
  await drag(shape(0),34,28);await shape(0).hover();
  assert.equal(await run(()=>current().shapes[0].y),2);
  await drag(shape(0).locator('.object-size'),14,10);
  assert.deepEqual(await run(()=>[current().shapes[0].width,current().shapes[0].height]),[252,103]);
  await go('C8');await menu('Insert','Text box…');
  await field('Shape name').fill('Meeting');await field('Linked cell').fill("'Rate card'!$B$1");
  await p.setViewportSize({width:390,height:844});
  await shot('phone');assert(await form.evaluate(x=>x.scrollWidth<=x.clientWidth+1));
  await action('Insert shape').click();
  await p.setViewportSize({width:1320,height:884});
  await run(()=>{
    model.renameSheet(1,'Days');book.sheets[1].name='Days';refreshFormulas();compute();render();
    select(0,0);shiftGrid('row',false);
  });
  assert.deepEqual(await run(()=>[current().shapes[0].link,current().shapes[0].y]),['B3',3]);
  assert.match(await run(()=>current().shapes[1].link),/Days/);
  assert.match(await run(()=>current().shapes[0].hyperlink.location),/Days/);
  await shape(0).focus();await press('Control+Enter');
  assert.deepEqual(await run(()=>[book.index,rect()]),[1,[1,0,1,0]]);
  await run(()=>switchTo(0));
  assert.equal(await shape(1).locator('.shape-text').textContent(),'Derby');
  await shape(1).click({button:'right'});
  await field('Linked cell').fill('');
  await field('Shape text').fill('Derby day\nAdmission & gate');
  await field('Shape name').fill('Doors');await field('Italic').check();
  await action('Save changes').click();
  await go('F3');await menu('Insert','Shapes…');
  await field('Shape').selectOption('bentConnector3');await field('Start').selectOption('diamond');
  await field('End').selectOption('stealth');await field('Line style').selectOption('dash');
  await form.locator('.shape-more summary').click();await field('Flip vertically').check();
  await action('Insert shape').click();
  assert.equal(await shape(2).locator('svg g').count(),2);
  await shape(2).focus();await press('Delete');
  assert.equal(await run(()=>current().shapes.length),2);await press('Control+z');
  assert.equal(await run(()=>current().shapes.length),3);
  await run(()=>{
    const s=current();
    change(()=>{
      const text='Gates • 9 AM\nAt stand 4';
      const runs=[{end:8,style:{}},{end:12,style:{color:'#a41e37',bold:true,size:24,font:'Arial'}},
        {end:text.length-1,style:{underline:'double'}},{end:text.length,style:{script:'superscript',strike:true}}];
      s.shapes.push({...shapeDefaults('textBox'),name:'Gate',text,runs,x:5,y:7,width:191,height:72,dx:0,dy:0});
      for(const [i,[kind]] of shapeTypes.entries()){
        const p={...shapeDefaults(kind),name:'Example '+i,x:1+i%7,y:12+3*Math.floor(i/7),dx:8,dy:5,width:94,height:55};
        if(kind==='line')p.text='Start';
        if(kind==='textBox'){p.text='4 pm';p.direction='vert270'}
        if(kind==='star5')p.angle=18;
        if(kind==='heart')p.print=false;
        if(kind==='flowChartInputOutput')p.hidden=true;
        s.shapes.push(p);
      }
      validateShapes(s);
    },true);
    view.scrollTo(0,0);$('toast').hidden=true;
  });
  assert.equal(await shape(3).locator('.rich-run').count(),4);
  await shape(3).dblclick();
  await field('Shape text').fill('Gates • 9 AM\nAt the stand 4');
  await action('Save changes').click();
  await shot('sheet');
  const count=await run(()=>shapeTypes.length);
  assert.equal(await p.locator('#charts .shape-frame').count(),count+3);
  assert.deepEqual(await run(()=>{
    const plan=printPlan('current',{...printPreferences(current()),fit:'page',orientation:'landscape'});
    const paper=renderPaper(plan,0);
    return [plan.pages.length,paper.querySelectorAll('.shape-frame').length,paper.querySelector('.shape-text').textContent];
  }),[1,count+2,'120']);
  const file=await exportFile('Excel workbook (.xlsx)');
  const parts=unzipSync(file),xml=strFromU8(parts['xl/drawings/drawing1.xml']);
  assert.match(xml,/textlink="B3"/);assert.match(xml,/type="stealth"/);assert.match(xml,/baseline="30000"/);
  assert.match(xml,/type="TxLink"/);assert.match(xml,/a:hlinkClick/);
  assert.match(xml,/vert="vert270"/);assert.match(xml,/a:gradFill/);
  assert.match(xml,/txBox="1"/);assert.match(xml,/sngStrike/);
  assert.equal((xml.match(/<a:prstGeom\b/g)||[]).length,count+4);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Shapes.xlsx',file);
  await openFile('Shape copy.xlsx',file);await p.waitForFunction(()=>book.name==='Shape copy');
  assert.deepEqual(await run(()=>current().shapes.slice(4).map(p=>p.kind)),await run(()=>shapeTypes.map(([k])=>k)));
  const [score,doors,connector,gate]=await run(()=>current().shapes);
  assert.deepEqual([score.link,score.gradient.stops[0].alpha,score.width,score.height,score.alt],['B3',.9,252,103,'Seat revenue']);
  assert.equal(score.gradient.angle,35);assert.equal(score.hyperlink.tooltip,'See the event');
  assert.equal(await shape(0).locator('linearGradient stop').count(),2);
  assert.equal(await run(()=>current().shapes[4].direction),'vert270');
  await shape(0).click({modifiers:['Control']});assert.equal(await run(()=>book.index),1);
  await run(()=>switchTo(0));
  assert.equal(doors.text,'Derby day\nAdmission & gate');assert(doors.italic);
  assert.deepEqual([connector.head,connector.tail,connector.dash,connector.flipY],['diamond','stealth','dash',true]);
  assert.equal(gate.text,'Gates • 9 AM\nAt the stand 4');
  assert.equal(gate.runs[1].style.color,'#a41e37');assert.equal(gate.runs[1].style.font,'Arial');
  assert.equal(gate.runs.at(-1).style.script,'superscript');assert.equal(gate.runs[2].style.underline,'double');
  assert.deepEqual(await run(()=>['heart','flowChartInputOutput','line'].map((key,i)=>{
    const p=current().shapes.find(x=>x.kind===key);return [p.print,p.hidden,p.text][i];
  })),[false,true,'Start']);
  await run(()=>writeCells(()=>set(1,1,'8')));
  assert.equal(await shape(0).locator('.shape-text').textContent(),'80');
  await shape(0).focus();await press('Enter');
  await action('Remove').click();assert.equal(await run(()=>current().shapes.length),count+3);
  await press('Control+z');assert.equal(await run(()=>current().shapes.length),count+4);
  assert(await run(()=>{
    const bad=structuredClone(current());bad.shapes[3].runs[0].end=-4;
    try{validateShapes(bad);return false}catch{return true}
  }));
});
