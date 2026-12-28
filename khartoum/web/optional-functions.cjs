'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Optional LAMBDA parameters, table headings, guided calls and Excel files',
async({p,assert,run,go,press,menu,click,exportFile,openFile})=>{
  const pairs=[
    ['LAMBDA(a,[b],IF(ISOMITTED(b),a/2,a*b))(12)',
      '_xlfn.LAMBDA(_xlpm.a,_xlop.b,IF(_xlfn.ISOMITTED(_xlpm.b),_xlpm.a/2,_xlpm.a*_xlpm.b))(12)'],
    ['LAMBDA([fee],[rate],fee+rate+Tickets[rate]+[rate])(5,8)',
      '_xlfn.LAMBDA(_xlop.fee,_xlop.rate,_xlpm.fee+_xlpm.rate+Tickets[rate]+[rate])(5,8)'],
    ['LAMBDA(qty, [fee] , LET(rate,qty,rate+fee))(3,2)',
      '_xlfn.LAMBDA(_xlpm.qty, _xlop.fee , _xlfn.LET(_xlpm.rate,_xlpm.qty,_xlpm.rate+_xlpm.fee))(3,2)'],
    ['LAMBDA([x],LAMBDA([x],x)(3)+x)(4)+x',
      '_xlfn.LAMBDA(_xlop.x,_xlfn.LAMBDA(_xlop.x,_xlpm.x)(3)+_xlpm.x)(4)+x'],
    ['"LAMBDA([x],_xlop.x)"&Orders[_xlop.x]', '"LAMBDA([x],_xlop.x)"&Orders[_xlop.x]'],
    ['LAMBDA([a],_xlop.a)(5)','_xlfn.LAMBDA(_xlop.a,_xlop.a)(5)']
  ];
  assert.deepEqual(await run(a=>a.map(([f,xml])=>[decodeFormula(xml).slice(1),encodeFormula(f)]),pairs),pairs);
  assert.deepEqual(await run(()=>Array.from(structuredTokens('=LAMBDA([x],IF(ISOMITTED(x),[x],t[x]))()'),a=>a.raw)),['[x]','t[x]']);
  const panel=p.locator('dialog.panel[open]').last();
  const field=name=>panel.getByLabel(name,{exact:true});
  const button=name=>panel.getByRole('button',{name,exact:true});
  await run(()=>loadBook({name:'Tickets',index:0,sheets:[sheet('Sales',[
    ['Base','Standard','Override','Free','No rate'],['100','','=ADD_TAX(A2,0.07)','=ADD_TAX(A2,0)','=ADD_TAX(A2,)'],
    ['12','=LAMBDA(a,[b],IF(ISOMITTED(b),a/2,a*b))(A3)','=LAMBDA(a,[b],IF(ISOMITTED(b),a/2,a*b))(A3,3)']
  ])]}));
  await menu('Formulas');await click('New function…');
  await field('Name').fill('ADD_TAX');
  await field('Parameters').fill('[amount], rate');
  await field('Formula').fill('=ROUND(amount*(1+IF(ISOMITTED(rate),0.1,rate)),2)');
  await button('Save').click();
  assert.match(await panel.locator('.problem').innerText(),/optional parameters after/i);
  await field('Parameters').fill('amount, [Amount]');await button('Save').click();
  assert.match(await panel.locator('.problem').innerText(),/distinct/i);
  await field('Parameters').fill('amount, [rate]');await button('Save').click();
  await go('B2');await press('Shift+F3');await p.fill('#functionQuery','ADD_TAX');await press('Enter');
  await field('amount').fill('A2');
  assert.equal(await field('rate').getAttribute('placeholder'),'Optional');
  assert.equal(await panel.locator('.arg-result:not([aria-busy])').innerText(),'110');
  await button('Apply formula').click();
  const values=()=>run(()=>['B2','C2','D2','E2','B3','C3'].map(addr=>valueAt(...position(addr))));
  const reference=['110','107','100','110','6','36'];
  assert.deepEqual(await values(),reference);
  assert.equal(await run(()=>raw(1,1)),'=ADD_TAX(A2)');
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Optional.xlsx',bytes);
  const parts=unzipSync(bytes);
  assert.match(strFromU8(parts['xl/workbook.xml']),/_xlfn\.LAMBDA\(_xlpm\.amount,_xlop\.rate,ROUND\(_xlpm\.amount\*\(1\+IF\(_xlfn\.ISOMITTED\(_xlpm\.rate\)/);
  assert.ok(strFromU8(parts['xl/worksheets/sheet1.xml']).includes(pairs[0][1].replace('(12)','(A3)')));
  await openFile('Reopened.xlsx',bytes);await p.waitForFunction(()=>book.name==='Reopened');
  assert.deepEqual(await values(),reference);
  await go('B2');await press('Control+F3');await button('Edit').click();
  assert.equal(await field('Parameters').inputValue(),'amount, [rate]');
  await field('Formula').fill('=ROUND(amount*(1+IF(ISOMITTED(rate),0.2,rate)),2)');
  await button('Save').click();assert.deepEqual(await values(),['120','107','100','120','6','36']);
  await press('Control+z');assert.deepEqual(await values(),reference);
  await run(()=>writeCells(()=>{set(0,1,'200');set(0,2,'20')}));
  assert.deepEqual(await values(),['220','214','200','220','10','60']);
});
