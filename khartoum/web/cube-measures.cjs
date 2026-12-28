'use strict';
const fs=require('node:fs'),{strFromU8,zipSync,unzipSync}=require('fflate');
require('./harness.cjs')('Formula measures, DAX iterators, relationships, names, ranking and worksheet fallback',
async({run,p,assert,menu,go,press,exportFile,openFile})=>{
  await run(()=>{
    const rows=[['AgentID','Amount','Cost','Units'],['100','50','40','2'],['200','100','35','4'],['100','150','85','2'],['400','15','30','1']];
    const ids=[['AgentID','Agent','Rate'],['100','Amal','0.1'],['200','Eve','0.2'],['300','Sam','0.3']];
    loadBook({name:'Show',index:0,sheets:[sheet('Orders',rows),sheet('Lookup',ids)]});
    createTable([0,0,3,4],'Sales');
    switchTo(1);createTable([0,0,2,3],'Agents');switchTo(0);
  });
  const dialog=p.locator('.model-panel'),editor=p.locator('.model-expression');
  const get=(name,parent=dialog)=>parent.getByLabel(name,{exact:true});
  const click=(name,parent=dialog)=>parent.getByRole('button',{name,exact:true}).click();
  const name=get('Formula measure name',editor),formula=get('Measure formula',editor);
  const add=async(label,text)=>{
    await click('Formula measure…');
    await name.fill(label);await formula.fill('='+text);
  };
  const save=async(label='Add')=>{
    await click(label,editor);
    assert.equal(await editor.count(),0,await editor.count()?await editor.locator('.problem').textContent():'');
    assert.equal(await dialog.locator('.problem').textContent(),'');
  };
  await go('B3');await menu('Data','Data model…');
  await click('Add relationship');
  await get('Value field 1').selectOption('Amount');
  await get('Measure name 1').fill('Revenue');await press('Tab');
  await add('Margin','DIVIDE([Margin],[Revenue])');
  await click('Add',editor);
  assert.match(await editor.locator('.problem').textContent(),/Circular/);
  await formula.fill('=DIVIDE([Revenue]-SUM(Sales[Cost]),');
  await get('Insert in measure',editor).selectOption('[Revenue]');
  await click('Insert',editor);await p.keyboard.type(')');
  assert.equal(await formula.inputValue(),'=DIVIDE([Revenue]-SUM(Sales[Cost]),[Revenue])');
  await get('Measure format',editor).selectOption('0.0%');
  await get('Rank the report by this measure',editor).check();
  await click('Check formula',editor);
  assert.equal(await editor.locator('.pivot-result b').textContent(),'39.7%');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-measure-editor.png'});
  await p.setViewportSize({width:390,height:844});
  assert.ok(await editor.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-measure-mobile.png'});
  await p.setViewportSize({width:1320,height:884});
  await save();
  await add('Commission','SUMX(Sales, Sales[Amount] * COALESCE(RELATED(Agents[Rate]),0))');await save();
  await add('Extended',"SUMX('Sales', [Amount] * Sales[Units])");await save();
  await get('Measure name 2').fill('Gross');await press('Tab');
  assert.match(await dialog.locator('.model-formula-row code').first().textContent(),/\[Gross\]/);
  await click('Remove measure 2');assert.match(await dialog.locator('.problem').textContent(),/Unknown measure/);
  await click('Extended');await name.fill('Billed');await save('Save');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-measure-preview.png'});
  await click('Create report');
  const grid=()=>run(()=>seq(7).map(j=>seq(5).map(x=>valueAt(x,j+1))));
  async function verify(fallback=false){
    const values=await grid();
    assert.deepEqual(values[2],['Agent','Margin','Gross','Commission','Billed']);
    assert.equal(values[1][0],fallback?'Worksheet formulas':'4 members');
    const expected=[['Grand total',125/315,315,40,815],['Eve',.65,100,20,400],['Amal',.375,200,20,400],
      ['(blank)',-1,15,0,15],['Sam','','','','']];
    for(const [j,row] of [values[0],...values.slice(3)].entries())for(const [k,cell] of row.entries()){
      const v=expected[j][k],context=JSON.stringify({row,j,k,v,fallback});
      if(typeof v==='string')assert.equal(cell,v,context);
      else assert.ok(cell&&Math.abs(+cell-v)<1e-12,context);
    }
  }
  await verify();
  assert.equal(await run(()=>styleAt(1,1).numFmt),'0.0%');
  await press('Control+z');assert.equal(await run(()=>book.dataModel),undefined);
  await press('Control+y');await verify();
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Measures.xlsx',file);
  const parts=unzipSync(file);
  assert.match(strFromU8(parts['customXml/item1.xml']),/COALESCE\(RELATED/);
  assert.match(strFromU8(parts['xl/worksheets/sheet3.xml']),/_xlfn\.XLOOKUP/);
  await openFile('Measures.xlsx',file);await p.waitForFunction(()=>book.name==='Measures');await verify();
  await run(()=>{
    switchTo(0);writeCells(()=>set(1,0,'Gross amount'));
    switchTo(1);writeCells(()=>set(2,0,"Agent's rate"));
    change(()=>{const t=current().tables[0];rewriteTable(t,'rename','Roster');t.name='Roster'});
    switchTo(2);
  });
  await verify();
  assert.match(await run(()=>book.dataModel.measures[2].formula),/Sales\[Gross amount\].*'Roster'\[Agent's rate\]/);
  await go('Lookup!C2');await run(()=>writeCells(()=>set(2,1,'0.4')));await go('Leaderboard!A4');
  assert.equal((await grid())[0][3],'100');
  await menu('Data','Data model…');await click('Commission');await name.fill('Payout');await save('Save');await click('Save model');
  assert.equal((await grid())[2][3],'Payout');
  delete parts['customXml/item1.xml'];
  await openFile('Fallback.xlsx',Buffer.from(zipSync(parts)));await p.waitForFunction(()=>book.name==='Fallback');
  assert.equal(await run(()=>book.dataModel),undefined);
  await verify(true);
  await go('Lookup!C2');await run(()=>writeCells(()=>set(2,1,'0.4')));await go('Leaderboard!A4');
  assert.equal((await grid())[0][3],'100');
});
