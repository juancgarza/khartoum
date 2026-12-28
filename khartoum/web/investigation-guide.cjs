'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url'),guideFile=require('./guide-file.cjs');
require('./harness.cjs')('Offline investigation, candidate trials against a receipt, review, and Undo',
async({p,file,run,assert,press,menu})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-investigate-')),requests=[];
  p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.url())});
  try{
    const page=guideFile(file,folder,'investigate');
    const desk=p.locator('.agent-workbench[open]'),button=name=>desk.getByRole('button',{name,exact:true});
    const click=name=>button(name).click({timeout:16000}),field=name=>desk.getByLabel(name,{exact:true});
    const shot=async tag=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:path.join(process.env.AUDIT_OUT,'investigate-'+tag+'.png')})};
    const layout=async tag=>{
      for(const width of [1280,768,590,390,320,1280]){
        await p.setViewportSize({width,height:840});
        const overflow=await desk.evaluate(d=>[d,...d.querySelectorAll('form,.aw-view,.iv-lead,.iv-fields,.iv-inputs,.iv-step,.iv-evidence,.iv-proof,.iv-proof .aw-table')]
          .filter(e=>e.scrollWidth>e.clientWidth+2).map(e=>e.className));
        assert.deepEqual(overflow,[],'width '+width+' '+tag);
        if(width===390||width===1280)await shot(tag+'-'+width);
      }
    };
    await p.goto(pathToFileURL(page).href);
    await desk.waitFor({timeout:30000});await p.waitForFunction(()=>document.fonts.status==='loaded');
    const snapshot=()=>run(()=>serializeBook()),before=await snapshot();
    const result=()=>run(()=>[model.getCellContent(1,4,4),model.getCell(0,5,5).text]);
    assert.equal(await p.inputValue('#address'),'E5');
    assert.deepEqual(await result(),['0','#DIV/0!']);
    await layout('intro');
    await field('Step limit').selectOption('1');
    await click('Allow formula access and investigate');
    await button('Allow up to 8 steps').waitFor();
    assert.equal(await desk.locator('.iv-step').count(),1);
    assert.match(await desk.innerText(),/Next check/);
    await click('Allow up to 8 steps');
    await button('Test possible values…').waitFor();
    assert.match(await desk.innerText(),/Shows!D4 feeds 4 starting formulas/);
    assert.equal(await desk.locator('.iv-step').count(),3);
    await layout('trail');
    await desk.locator('.iv-step summary').nth(1).click();
    assert.equal(await desk.locator('.iv-route').count(),4);
    await layout('paths');
    const wait=p.waitForEvent('download');await click('Save investigation');
    const recipe=fs.readFileSync(await (await wait).path());
    assert.deepEqual(JSON.parse(recipe),{format:'khartoum.recipe/v1',steps:[{tool:'investigate',args:{address:'Statement!E5',budget:8}}]});
    await click('Test possible values…');
    assert.equal(await field('Candidate values').inputValue(),'17 18 19');
    assert.equal(await field('Expected result 1').inputValue(),'4380');
    await field('Expected result 1').fill('4381');await click('Test candidates');
    await desk.getByText(/No candidate cleared/).waitFor();assert.equal(await button('Review 1 edit').count(),0);
    await field('Expected result 1').fill('4380');await click('Add expected result');await click('Remove check 2');
    await click('Test candidates');await button('Review 1 edit').waitFor();
    assert.equal(await desk.getByText('Wrong result',{exact:true}).count(),2);
    await layout('receipt');
    await field('Candidate values').fill('18 18');
    assert.equal(await button('Review 1 edit').count(),0);await click('Test candidates');
    assert.match(await desk.innerText(),/different numbers/);
    await field('Candidate values').fill('17 18 19');await click('Test candidates');await click('Review 1 edit');
    assert(await button('Apply 1 input').isDisabled());
    await field('Allow formula access for these checks').check();
    await click('Run checks');
    await desk.getByText(/Proposed 72 of 72 passed/).first().waitFor();
    assert.equal(await snapshot(),before);
    await click('Apply 1 input');await desk.waitFor({state:'hidden'});
    assert.deepEqual(await result(),['18','4380']);await shot('reviewed');
    await menu('Review','Investigate workbook…');await click('Allow formula access and investigate');
    await desk.getByText(/No issues found in these checks/).waitFor();
    assert.equal(await button('Test possible values…').count(),0);await press('Escape');
    await press('Control+z');assert.equal(await snapshot(),before);
    assert.deepEqual(await result(),['0','#DIV/0!']);
    assert.deepEqual(requests,[]);
    if(process.argv.includes('--write'))fs.writeFileSync(path.join(__dirname,'../examples/Intermission-Investigate.khrecipe.json'),recipe);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
},{offline:true});
