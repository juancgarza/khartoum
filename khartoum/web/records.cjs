const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Typed records, field extraction, table edits and file interchange',async({p,assert,run,go,press,click,exportFile,openFile})=>{
  await run(()=>{
    const s=sheet('Tack inventory',[
      ['Item','Units','Unit price','Verified','','Stock cards','Reserved'],
      ['Saddle','2','185','TRUE','','=Stock[#Entities]','Audit'],
      ['Harness','3','62.5','FALSE'],
      ['Brush','4','12','TRUE'],[],
      ['=ENTITY("Western lot","Source",F2,"Sizes",B2:C3,"Net",FORMATNUMBER(B2*C2,"$0.00")).SetIcon(96)'],
      ['=A6.Source.Units','=A6.Net+1','=A6.Unknown','=A6.Source.[Unit price]'],
      ['=SUM(Stock[#Entities].[Unit price])','=A6.Source.SetFields("Extra",8).Extra'],
      ['=FORMATNUMBER(1/3,"0.00")','=A9*3','=FIELDVALUE(F3,"Verified")','=FORMATNUMBER(B3,"")','=D9+2'],
    ]);
    s.widths={0:170,2:124,5:165};
    s.styles={C2:{format:'currency'},C3:{format:'currency'},C4:{format:'currency'}};
    loadBook({name:'Inventory cards',index:0,sheets:[s,sheet('Lookups',[["='Tack inventory'!F3.[Unit price]"]])]});
    createTable([0,0,3,3],'Stock',{totals:true});
  });
  const results=()=>run(()=>[
    ...[1,2,3].map(y=>valueAt(5,y)),...seq(4).map(x=>valueAt(x,6)),
    ...seq(2).map(x=>valueAt(x,7)),...seq(5).map(x=>valueAt(x,8)),model.getCell(1,1,1)?.formatted
  ]);
  const expected=['Saddle','Harness','Brush','2','371','#FIELD!','$185.00','259.5','8','0.33','1','FALSE','','5','$62.50'];
  assert.deepEqual(await results(),expected);
  assert.equal(await p.locator('.record-badge').count(),4);
  assert.deepEqual(await run(()=>[
    translated('=F2.[Unit price]+F3.Units+$F$3.Verified+F2#.Units',1,2),
    translated("=A6.[Id A1]+A6.Source.Units+F3.[Slot '[1']]",1,2),
    translated("='Tack inventory'!F3.[Unit price]",0,1),
    formulaCompletions('=F2.[un').map(c=>c.name),
    formulaCompletions("='Tack inventory'!F2.Ver")[0].text,
    formulaCompletions('=Stock[#Ent')[0].text,formulaCompletions('=Stock[#Entities].Un')[0].text,
    formulaCompletions('="F2.Un').length,formulaCompletions('=F2.GetFieldN')[0].text,
    tokensOf('=F2.[A1]+A3#.Rate+B4').filter(c=>c.token.Reference).map(c=>c.raw)
  ]),['=G4.[Unit price]+G5.Units+$F$3.Verified+G4#.Units',"=B8.[Id A1]+B8.Source.Units+G5.[Slot '[1']]","='Tack inventory'!F4.[Unit price]",['Unit price','Units'],'Verified','[#Entities]','[Unit price]',0,'GetFieldNames()',['F2','A3','B4']]);
  const card=p.locator('.record-panel'),target=card.getByLabel('Insert at');
  const open=addr=>p.getByRole('button',{name:'View fields in '+addr,exact:true}).click();
  await open('F2');
  await card.getByRole('button',{name:'Unit price',exact:true}).click();
  assert.equal(await card.locator('strong.number').first().textContent(),'$185.00');
  assert.equal(await target.inputValue(),'H2');
  await card.getByText('Extract from all rows').click();
  assert.equal(await card.locator('code').textContent(),'=F2#.[Unit price]  →  H2:H4');
  await target.fill('F2');assert(await card.locator('.primary').isDisabled());
  await target.fill('G2');assert(await card.locator('.primary').isDisabled());
  await target.fill('H2');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-record-card.png'});
  await click('Insert field');
  assert.deepEqual(await run(()=>[raw(7,1),valueAt(7,1),valueAt(7,2),valueAt(7,3),raw(6,1)]),
    ['=F2#.[Unit price]','$185.00','$62.50','$12.00','Audit']);
  await press('Control+z');
  assert.equal(await run(()=>valueAt(7,1)),'');
  await press('Control+y');
  await go('I2');await p.keyboard.type('=F2#.Uni');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-record-complete.png'});
  await p.keyboard.type('tS');await press('Tab');await press('Enter');
  assert.deepEqual(await run(()=>[raw(8,1),valueAt(8,1),valueAt(8,3)]),['=F2#.Units','2','4']);
  await go('C2');await run(()=>format({format:'percent'}));
  assert.equal(await run(()=>valueAt(7,1)),'18500.00%');
  await press('Control+z');
  await go('C3');await p.keyboard.type('12');await press('Enter');
  assert.equal(await run(()=>valueAt(7,2)),'$12.00');
  await press('Control+z');
  await go('A6');await press('Control+Shift+F5');
  await card.getByRole('button',{name:'Sizes',exact:true}).click();
  assert.equal(await card.locator('strong.array').textContent(),'2 × 2 array');
  await target.fill('F4');assert(await card.locator('.primary').isDisabled());
  await target.fill('F5');assert(await card.locator('.primary').isEnabled());
  await target.fill('F6');await click('Insert field');
  assert.deepEqual(await run(()=>[raw(5,5),valueAt(5,5),valueAt(6,6)]),['=A6.Sizes','2','62.5']);
  const xlsx=await exportFile('Excel workbook (.xlsx)');
  const xml=strFromU8(unzipSync(xlsx)['xl/worksheets/sheet1.xml']);
  assert.match(xml,/_xlfn\.ENTITY\(/);
  assert.match(xml,/_xlfn\.FIELDVALUE\(/);
  assert.match(xml,/_xlfn\.FORMATNUMBER\(/);
  assert.match(xml,/_xlfn\.ANCHORARRAY\(F2\)\.\[Unit price\]/);
  assert.match(xml,/<c [^>]*r="A8"[^>]*cm="1"[^>]*><f [^>]*ref="A8"/);
  await run(()=>loadBook(decodeBook(JSON.parse(serializeBook()))));
  assert.deepEqual(await results(),expected);
  await run(()=>loadBook(fromExcel(excelBytes(),'Reopened')));
  assert.deepEqual(await results(),expected);
  assert.deepEqual(await run(()=>[raw(7,1),valueAt(7,2),raw(5,5),valueAt(6,6)]),['=F2#.[Unit price]','$62.50','=A6.Sizes','62.5']);
  await run(()=>writeCells(()=>set(2,0,'Cost')));
  assert.deepEqual(await run(()=>[raw(0,7),valueAt(0,7)]),['=SUM(Stock[#Entities].Cost)','259.5']);
  assert.deepEqual(await run(()=>[raw(7,1),valueAt(7,2),book.sheets[1].rows[0][0],model.getCell(1,1,1).formatted]),['=F2#.Cost','$62.50',"='Tack inventory'!F3.Cost",'$62.50']);
  await press('Control+z');
  await run(()=>change(()=>convertTable(current().tables[0])));
  assert.equal(await run(()=>valueAt(0,7)),'259.5');
  await press('Control+z');
  await p.setViewportSize({width:375,height:720});
  await go('F3');await open('F3');
  assert(await card.evaluate(el=>el.scrollWidth<=el.clientWidth+1&&el.getBoundingClientRect().right<=innerWidth));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-record-mobile.png'});
  await press('Escape');
  await run(()=>loadBook(fromExcel(excelBytes(true),'Values only')));
  assert.deepEqual(await run(()=>[raw(5,2),valueAt(7,2),raw(7,2),document.getElementsByClassName('record-badge').length]),['Harness','62.5','62.5',0]);
  await go('H3');
  assert.equal(await p.locator('#cell-H3 span').first().textContent(),'$62.50');
});
