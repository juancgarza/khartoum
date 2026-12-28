// Run in an isolated browser context. Return through the ordinary worksheet
// after editing and reopening the portable report.
import assert from 'node:assert/strict';

export async function exercise(page,url){
  const width=page.viewportSize().width;
  const ready=async()=>{
    await page.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded',null,{timeout:60000});
    await page.evaluate(()=>storageState.pending);
    assert.equal(await page.evaluate(()=>networkOff()),true);
  };
  const root='khartoum.workbook.v1';
  const saved=await page.evaluate(k=>localStorage.getItem(k),root);
  const link=page.getByRole('link',{name:'Live sheet'});
  assert.equal(await link.getAttribute('href'),'/scorecard/');
  assert.equal(await page.locator('.fn-actions a').getAttribute('href'),'/scorecard/');
  await link.click();
  await ready();
  assert.equal(page.url(),url+'scorecard/');
  const state=await page.evaluate(()=>({
    key,name:book.name,active:current().name,sheets:book.sheets.length,start:valueAt(1,1),
    result:valueAt(0,2),matched:valueAt(5,4),scored:valueAt(4,4),
    right:Math.max(...['B2','A3'].map(cell=>$('cell-'+cell).getBoundingClientRect().right))
  }));
  assert.match(state.key,/^khartoum\.workbook\.v1\.portable\.[a-f0-9]{32}$/);
  assert.equal(state.name,'Khartoum Compatibility');
  assert.equal(state.sheets,12);assert.equal(state.active,'Lookup');
  assert.equal(state.start,'XLOOKUP');
  assert(+state.scored>0&&+state.matched>0);
  assert.equal(state.result,state.matched+' of '+state.scored+' scored cases matched');
  assert(state.right<=width+1,'The lookup or result extends beyond the phone viewport at '+width+' px.');
  if(process.env.KH_SITE_PROOF)await page.screenshot({path:process.env.KH_SITE_PROOF+'-lookup-'+width+'.png'});
  await page.locator('#cell-B2').click();
  await page.keyboard.type('BESSELI');
  await page.keyboard.press('Enter');
  await page.waitForFunction(()=>valueAt(0,4)==='BESSELI');
  await page.evaluate(()=>storageState.pending);
  const other=await page.evaluate(()=>+valueAt(6,4));
  assert(other>0);
  await page.reload();
  await ready();
  assert.equal(await page.evaluate(()=>key),state.key);
  assert.equal(await page.evaluate(()=>valueAt(1,1)),'BESSELI');
  assert.equal(await page.evaluate(()=>+valueAt(6,4)),other);
  await page.locator('#file').click();
  await page.getByText('Open original snapshot…',{exact:true}).click();
  await page.getByRole('button',{name:'Open copy',exact:true}).click();
  await page.waitForFunction(()=>current().name==='Lookup'&&valueAt(1,1)==='XLOOKUP');
  await page.evaluate(()=>storageState.pending);
  assert.equal(await page.evaluate(k=>localStorage.getItem(k),root),saved);
  await page.goto(url);
  await ready();
  assert.equal(await page.evaluate(()=>key),root);
  assert.equal(await page.evaluate(()=>originalSnapshot),'');
  assert.notEqual(await page.evaluate(()=>book.name),state.name);
  console.log('Opened Lookup, edited B2, refreshed, restored a copy and verified a separate library at',width,'px.');
}
