'use strict';
// Full file path from a packaged CLI or saved model proposal into the
// worksheet, then back out into fresh CLI sessions in both file formats.
const fs=require('node:fs'),path=require('node:path'),os=require('node:os');
const {execFileSync}=require('node:child_process');
const cli=path.resolve(process.env.KH_TEST_CLI||path.join(__dirname,'dist/khartoum.cjs'));
const examples=path.resolve(process.env.KH_EXAMPLES||path.join(__dirname,'../examples'));
function runCLI(...args){
  return JSON.parse(execFileSync(process.execPath,[cli,...args],{encoding:'utf8',timeout:30000}));
}
require('../web/harness.cjs')('CLI → worksheet review → native and Excel → fresh CLI → undo',
async({p,assert,go,run,press,openFile,exportFile})=>{
  const dir=fs.mkdtempSync(path.join(os.tmpdir(),'kh-agent-review-'));
  try{
    const work=p.locator('.agent-workbench[open]');
    const click=name=>work.getByRole('button',{name,exact:true}).click();
    const requests=[];
    p.on('request',req=>{if(/^https?:/.test(req.url()))requests.push(req.url().split(':')[0])});
    const samples=[
      {name:'Matinee',input:'Orders!C3',output:'Orders!E3',goal:120,to:5,command:'goal_seek',
        args:{input:'Orders!C3',output:'Orders!E3',goal:120},plan:process.env.KH_MATINEE_PLAN},
      {name:'Projector',input:'Plan!G5',output:'Plan!H8',goal:21,to:250,command:'preview_inputs',
        args:{edits:[{address:'Plan!G5',value:250}],watch:['Plan!D8','Plan!F8','Plan!H8']},plan:process.env.KH_PROJECTOR_PLAN}
    ];
    for(const {name,input,output,goal,to,command,args,plan} of samples){
      for(const ext of ['xlsx','khartoum']){
        const filename=name+'.'+ext,source=path.join(examples,filename);
        const sheet=input.split('!')[0],original=fs.readFileSync(source);
        const result=runCLI('--sheet',sheet,'--tools',command,source,command,JSON.stringify(args));
        const document=JSON.parse(fs.readFileSync(plan||path.join(examples,name+'.khplan.json')));
        const job=path.join(examples,name+'.khrecipe.json');
        // Compare like-for-like with the full set of visible tabs in the
        // workbench. Changed-cell counts in a scoped run cover only its tabs.
        const replay=runCLI(source,'run',job);
        if(name==='Projector'){
          const restricted=runCLI('--sheet',sheet,source,'run',job).steps[0].result;
          const full=replay.steps[0].result;
          assert.deepEqual(restricted.comparisons,full.comparisons);
          assert(restricted.rows[1].changed<full.rows[1].changed);
        }
        assert.deepEqual(document,result.proposal);assert.equal(document.edits[0].to,to);
        assert.equal(document.watch.find(w=>w.address===output).to.value,goal);
        await openFile(filename,original);
        await p.waitForFunction(({name,ext})=>book.name===name&&(ext==='xlsx')===(book.importKind==='xlsx'),{name,ext});
        await go(input);
        const values=()=>run(ids=>ids.map(id=>valueAt(...position(id.split('!')[1]))),[input,output]);
        const before=await values();
        await p.click('#agent');await click('Recipes');
        await work.locator('input[type=file]').setInputFiles(job);
        const title=name==='Matinee'?'Column profile':'Compare inputs';
        await work.getByRole('button',{name:'Remove step 1 · '+title,exact:true}).waitFor();
        await click('Run recipe');
        const pending=p.waitForEvent('download');await click('Save results');
        const evidence=JSON.parse(fs.readFileSync(await (await pending).path()));
        assert.deepEqual(evidence,replay);assert.deepEqual(await values(),before);
        await click('Review proposal');
        await work.locator('input[type=file]').setInputFiles({
          name:'Proposal.khplan.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(document))
        });
        await click('Check proposal');
        assert.equal(await work.locator('.problem').textContent(),'');
        assert.deepEqual(await values(),before);
        await click('Apply 1 input');await work.waitFor({state:'hidden'});
        assert.deepEqual(await values(),[String(to),String(goal)]);
        for(const [kind,label] of [['xlsx','Excel workbook (.xlsx)'],['khartoum','Khartoum workbook']]){
          const dest=path.join(dir,name+'.'+kind);
          fs.writeFileSync(dest,await exportFile(label));
          for(const [address,target] of [[input,to],[output,goal]]){
            const read=runCLI('--sheet',sheet,'--tools','read_range',dest,'read_range',address);
            assert.equal(read.cells[0].value,target);
          }
        }
        await press('Control+z');assert.deepEqual(await values(),before);
        assert.deepEqual(fs.readFileSync(source),original);
        console.log(filename,'reviewed, applied, exported twice and undone');
      }
    }
    for(const ext of ['xlsx','khartoum']){
      const filename='Continuity.'+ext,source=path.join(examples,filename),original=fs.readFileSync(source);
      const job=path.join(examples,'Continuity.khrecipe.json');
      const scan=runCLI('--sheet','Shows','--tools','audit_formulas,check_cells',source,'run',job);
      assert.deepEqual(scan.checks,{checked:3,passed:0,failed:3,ok:false});
      const args={range:'Shows!D9:G20',addresses:scan.steps[0].result.items.map(e=>e.address),
        watch:['Shows!D5','Shows!F5','Shows!J5']};
      const proposal=path.join(dir,'Review-'+ext+'.khplan.json');
      const preview=runCLI('--sheet','Shows','--formulas','--tools','preview_repairs','--plan-out',proposal,
        source,'preview_repairs',JSON.stringify(args));
      assert.deepEqual(preview.proposal,JSON.parse(fs.readFileSync(path.join(examples,'Continuity.khplan.json'))));
      await openFile(filename,original);
      await p.waitForFunction(ext=>book.name==='Continuity'&&(ext==='xlsx')===(book.importKind==='xlsx'),ext);
      await go('F11');
      const totals=()=>run(()=>['D5','F5','J5','J20'].map(id=>valueAt(...position(id))));
      const before=await totals();
      assert.deepEqual(before,['4930','360','4040','REVIEW NEEDED']);
      await p.click('#agent');await click('Review proposal');
      await work.locator('input[type=file]').setInputFiles(proposal);
      await click('Check proposal');assert.deepEqual(await totals(),before);
      await click('Apply 3 formulas');await work.waitFor({state:'hidden'});
      assert.deepEqual(await totals(),['5290','0','4232','BALANCED']);
      for(const [kind,label] of [['xlsx','Excel workbook (.xlsx)'],['khartoum','Khartoum workbook']]){
        const dest=path.join(dir,'Continuity.'+kind);
        fs.writeFileSync(dest,await exportFile(label));
        const result=runCLI('--require-pass',dest,'run',job);
        assert.deepEqual(result.checks,{checked:3,passed:3,failed:0,ok:true});
        assert.equal(result.steps[0].result.formulas,24);
      }
      await press('Control+z');assert.deepEqual(await totals(),before);
      assert.deepEqual(fs.readFileSync(source),original);
      console.log(filename,'reviewed, reconciled, rechecked in both formats and undone');
    }
    const job=path.join(examples,'Continuity-Rules.khrecipe.json');
    const files=['Continuity.xlsx','Continuity-Reviewed.xlsx'].map(name=>path.join(examples,name));
    const expected=runCLI('--verify','--details','batch',job,...files);
    assert.deepEqual(expected.totals,{files:2,passed:1,review:1,observed:0,errors:0,verified:2,checked:12,failed:4});
    await p.click('#agent');await click('Recipes');
    await work.locator('input[type=file]').setInputFiles(job);
    await work.getByRole('button',{name:'Remove step 1 · Check table'}).waitFor();
    await click('Check files…');
    await work.locator('input[type=file]').setInputFiles(files);await click('Run on files');
    await work.getByRole('button',{name:'Excel report',exact:true}).waitFor({timeout:60000});
    await work.getByLabel('Include file names and addresses in exports').check();
    const download=p.waitForEvent('download');await click('Save JSON');
    const exported=JSON.parse(fs.readFileSync(await (await download).path(),'utf8'));
    assert.deepEqual(exported,expected);
    console.log('File checks match across the standalone CLI and offline worksheet');
    assert.deepEqual(requests,[]);
  }finally{fs.rmSync(dir,{recursive:true,force:true})}
});
