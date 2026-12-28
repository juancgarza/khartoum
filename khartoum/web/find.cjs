'use strict';
require('./harness.cjs')('Find All, wildcard boundaries, notes, comments, formats and selection filters',
async({p,assert,run,go,press,menu})=>{
  await run(()=>{
    const s=sheet('North',[['Horse','Gate','Total'],['Misty','11','=B2+1'],['Molly','12','=B3+1'],['Mist','13','=B4+1'],['Misty','14','="Misty"'],['Mix*y','15']]);
    s.notes={A3:'Review next week',C2:'Review today'};
    s.styles.A3={bold:true};s.styles.A5={bold:true};s.styles.B1={bold:true};
    loadBook({name:'Find',index:0,sheets:[s,sheet('South',[['Misty'],['Mark']])]});
    change(()=>{current().threads={C3:{resolved:false,messages:[{id:reviewId(),author:commentAuthor('Alex'),text:'Review this morning'}]}}},true);
  });
  const checks=await run(()=>{
    const match=(p,v,whole=false,match=false)=>cellMatcher(p,{wildcards:true,whole,match}).replace(v,'#');
    return [match('M?LLY','molly'),match('M?LLY','molly',false,true),match('🐎?A','🐎😘A'),match('~*','a*b*c'),match('~~','ab~~c'),
      match('??','abcdefg'),match('a**b','xxxxaababc'),match('*','abcdef'),match('A*','baaa',true),
      match('foo','xfoofoo'),match('~?','?.'),match('A{2}','A{2}A'),match('A*B','ABAB xy')];
  });
  assert.deepEqual(checks,['#','molly','#','a#b#c','ab##c','###g','xxxx#c','#','baaa','x##','#.','#A','# xy']);
  const dlg=p.locator('#finder'),get=name=>dlg.getByLabel(name,{exact:true});
  const search=async(text,expected)=>{
    await get('Find').fill(text);await dlg.getByRole('button',{name:'Find All',exact:true}).click();
    assert.deepEqual(await dlg.locator('.find-match').evaluateAll(nodes=>nodes.map(n=>n.getAttribute('aria-label'))),expected);
  };
  await go('A2:A4');await press('Control+f');
  assert.ok(await get('Selection').isChecked());
  await search('m*Y',['North!A2','North!A3']);
  await get('All sheets').check();
  await search('m*Y',['North!A2','North!A3','North!A5','North!C5','North!A6','South!A1']);
  await get('Search order').selectOption('column');
  await search('m*Y',['North!A2','North!A3','North!A5','North!A6','North!C5','South!A1']);
  await get('Look in').selectOption('formulas');await search('=B?+1',['North!C2','North!C3','North!C4']);
  await get('Look in').selectOption('notes');await search('review*',['North!A3','North!C2']);
  await get('Look in').selectOption('comments');await search('Review',['North!C3']);
  await get('Look in').selectOption('values');await search('Mix~*y',['North!A6']);
  await search('Mist?',['North!A2','North!A5','North!C5','South!A1']);
  await dlg.getByLabel('South!A1').click();assert.equal(await run(()=>current().name),'South');
  await dlg.getByLabel('North!A5').click();
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-find.png'});
  await p.setViewportSize({width:390,height:844});
  assert.ok(await dlg.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-find-mobile.png'});
  await p.setViewportSize({width:1320,height:884});
  await dlg.getByText('Select 3 on North').click();
  assert.equal(await p.inputValue('#address'),'A2,A5,C5');
  await press('Escape');await go('A3');
  await menu('Edit','Find and replace…');
  await get('Same format').check();await search('M*',['North!A3','North!A5']);
  await get('Same format').uncheck();await search('Mist?',['North!A2','North!A5','North!C5']);
  await get('Replace with').fill('Fern');
  await dlg.getByText('Replace all',{exact:true}).click();await press('Escape');
  assert.deepEqual(await run(()=>[raw(0,1),raw(0,4),raw(2,4)]),['Fern','Fern','="Misty"']);
  await press('Control+z');
  assert.deepEqual(await run(()=>[raw(0,1),raw(0,4)]),['Misty','Misty']);
});
