require('./harness.cjs')('Offline saved external values, explicit consent and workbook isolation',async({p,assert,run,menu,press})=>{
  const connections=[];
  p.on('request',r=>{if(/^https?:/i.test(r.url()))connections.push(r.url())});
  const before=await run(()=>{
    loadBook({name:'Catalog',index:0,sheets:[sheet('Current',[
      ["=SUM('[1]Last season'!A1:A2)","='[1]Last season'!B2","='[1]Last season'!C2","='[1]Last season'!D2"],
      ["='[1]Last season'!E2","='[1]Last season'!F2","='[2]Last season'!A1"],
      ["=\"'[1]Last season'!G2\""]
    ]),sheet('Last season',[['99']]),sheet('Saved 1 Last season',[['12']])]});
    const files=unpackWorkbook(excelBytes());
    const wb=xmlPart(files,'xl/workbook.xml'),rels=xmlPart(files,'xl/_rels/workbook.xml.rels');
    const refs=xmlChild(wb.documentElement,'externalReferences');
    const id=addRelationship({rels},'externalLink','externalLinks/externalLink3.xml');
    xmlChild(refs,'externalReference',{'r:id':id});
    const next=addRelationship({rels},'externalLink','https://example.invalid/other.xml',true);
    xmlChild(refs,'externalReference',{'r:id':next});
    savePart(files,'xl/workbook.xml',wb);savePart(files,'xl/_rels/workbook.xml.rels',rels);
    const ext=newDocument('externalLink');
    const source=xmlChild(ext.documentElement,'externalBook',{'r:id':'rId1'});
    const names=xmlChild(source,'sheetNames');
    xmlChild(names,'sheetName',{val:'Other'});xmlChild(names,'sheetName',{val:'Last season'});
    const set=xmlChild(source,'sheetDataSet'),linked=xmlChild(set,'sheetData',{sheetId:1,refreshError:1});
    const first=xmlChild(linked,'row',{r:1}),second=xmlChild(linked,'row',{r:2});
    const put=(r,value,t)=>xmlChild(xmlChild(r.endsWith('1')?first:second,'cell',{r,t}),'v',{},value);
    put('A1','18');put('A2','2.5');put('B2','Offsite sample','str');put('C2','1','b');
    put('D2','=1+2','str');put('E2','#DIV/0!','e');put('F2','@SUM(A1:A2)','n');
    put('G2','Omitted data','str');put('XFE2','Outside grid','str');
    savePart(files,'xl/externalLinks/externalLink3.xml',ext);
    const relDoc=newDocument('Relationships',nsPackage);
    addRelationship({rels:relDoc},'externalLinkPath','https://example.invalid/workbook.xlsx',true);
    savePart(files,'xl/externalLinks/_rels/externalLink3.xml.rels',relDoc);
    loadBook(fromExcel(Codec.zipSync(files),'Linked'));
    change(()=>{current().hideGrid=true});
    const rawJson=serializeBook();
    const parts=unpackWorkbook(excelBytes());
    return [valueAt(0,0),book.sheets.length,workbookLinkGroups().length,rawJson.includes('Offsite sample'),
      rawJson.includes('example.invalid'),JSON.stringify(book).includes('Omitted data'),
      Object.keys(parts).some(k=>k.startsWith('xl/externalLinks/'))];
  });
  assert.deepEqual(before,['#REF!',3,2,false,false,false,false]);
  const choose=async()=>{
    await menu('Data','Workbook links…');
    await p.getByLabel('Local source').selectOption({label:'Saved snapshot · 6 values'});
  };
  await choose();
  const dialog=p.locator('.link-panel');
  assert.equal(await dialog.getByText('Offsite sample',{exact:true}).count(),1);
  assert.equal(await dialog.getByText('Omitted data',{exact:true}).count(),0);
  assert.match(await dialog.textContent(),/incomplete or out of date.*refresh error/);
  assert.match(await dialog.locator('.after').first().textContent(),/Saved 1 Last season 2/);
  assert.equal(await run(()=>book.sheets.length),3);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-linked-values.png'});
  await dialog.locator('.primary').click();
  const adopted=()=>run(()=>[book.sheets.length,workbookLinkGroups().length,valueAt(0,0),valueAt(1,0),
    valueAt(2,0),valueAt(3,0),valueAt(0,1),valueAt(1,1),valueAt(2,1),valueAt(0,2),
    model.getCell(book.index,1,4).type,book.sheets[3].name,serializeBook().includes('Omitted data'),
    serializeBook().includes('example.invalid')]);
  const expected=[4,1,'20.5','Offsite sample','TRUE','=1+2','#DIV/0!','0','#REF!',"'[1]Last season'!G2",2,'Saved 1 Last season 2',false,false];
  assert.deepEqual(await adopted(),expected);
  await press('Control+z');
  assert.deepEqual(await run(()=>[book.sheets.length,raw(0,0),serializeBook().includes('Offsite sample')]),[3,"=SUM('[1]Last season'!A1:A2)",false]);
  await choose();await press('Escape');await press('Control+y');
  assert.deepEqual(await adopted(),expected);
  await run(()=>loadBook(fromExcel(excelBytes(),'Reopened')));
  assert.deepEqual(await adopted(),expected);
  await run(()=>{switchTo(3);writeCells(()=>set(0,0,'10'));switchTo(0)});
  assert.equal(await run(()=>valueAt(0,0)),'12.5');
  assert.deepEqual(connections,[]);
});
