'use strict';
require('./harness.cjs')('Block hidden, protected and overlapping inputs, check growth and shrinkage, and require an error review',
async({p,run,assert,menu,press})=>{
  const before=await run(()=>{
    loadBook({name:'Batches',index:0,sheets:[sheet('Results',[['Batch'],['1'],['2']]),sheet('Totals',[['=SUM(Results!A2:A22)','=1/(A1-55)']])]});
    const plan={source:{kind:'series',series:'numbers',name:'Batch',start:1,count:10,delta:1},steps:[]};
    change(()=>current().query={source:'transform',plan,width:1,height:3});
    return [valueAt(0,2),model.getCell(1,1,1).text,undo.length];
  });
  assert.deepEqual(before.slice(0,2),['2','3']);
  const target={sheet:'Results'};
  const guard=async (update,error)=>{
    const state=await run(()=>serializeBook());
    await run(update);
    await assert.rejects(run(args=>reviewAgentRefresh(args).changed,target),error);
    await p.click('#undo');assert.equal(await run(()=>serializeBook()),state);
  };
  await guard(()=>change(()=>put(current(),0,9,'reserved')),/needs space at A10/);
  await guard(()=>change(()=>put(current(),0,1,'=1')),/formula at Results!A2/);
  await guard(()=>change(()=>current().protection={sheet:true}),/Unprotect/);
  await guard(()=>change(()=>current().query.plan.source={kind:'range',ref:'Results!A1:A3'}),/outside this result/);
  await guard(()=>change(()=>current().query.plan.source={kind:'local',sql:'SELECT 1'}),/workbook inputs only/);
  await guard(()=>change(()=>{
    book.sheets[1].hidden=true;
    current().query.plan.source={kind:'range',ref:'Totals!A1:A2'};
  }),/visible, granted inputs/);
  const work=p.locator('.agent-workbench[open]'),btn=name=>work.getByRole('button',{name,exact:true});
  const apply=btn('Apply refresh');
  await p.setViewportSize({width:393,height:850});
  await menu('Data','Preview refresh…');await btn('Preview changes').click();
  assert.match(await work.innerText(),/New errors\s+1/);
  assert(await apply.isDisabled());
  await work.getByRole('checkbox',{name:/reviewed the errors/}).check();
  assert(await apply.isEnabled());
  if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/refresh-mobile.png'});
  assert(await work.evaluate(d=>d.scrollWidth<=d.clientWidth+1));
  await apply.click();await work.waitFor({state:'detached',timeout:5500});
  const data=()=>run(()=>[current().query.height,valueAt(0,10),model.getCell(1,1,1).text,model.getCell(1,1,2).type,undo.length]);
  assert.deepEqual(await data(),[11,'10','55',16,before[2]+1]);
  const shrink=await run(async args=>{
    change(()=>current().query.plan.source.count=1);
    const review=reviewAgentRefresh(args);
    const last=refreshReviewPage(review,review.direct,8,8);
    await applyReviewedRefresh(review);
    return [review.direct.length,review.clearedErrors,last[0].address,last[0].after];
  },target);
  assert.deepEqual(shrink,[9,1,'Results!A11',{type:'blank',value:null}]);
  assert.deepEqual(await data(),[2,'','1',1,before[2]+3]);
  await press('Control+z');assert.deepEqual(await data(),[11,'10','55',16,before[2]+2]);
},{offline:true});
