'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Saved model selection, column decoding, local reports and undo',async({p,assert,run,menu,press,go,exportFile,openFile})=>{
  await run(()=>loadBook({name:'Blank',index:0,sheets:[sheet('Sales',[['Keep me']])]}));
  await menu('Data','Import model tables…');
  const dialog=p.locator('.model-import'),get=name=>dialog.getByLabel(name,{exact:true});
  const button=name=>dialog.getByRole('button',{name,exact:true});
  const upload=get('Excel workbook');
  const blank=Buffer.from(await run(()=>toBase64(excelBytes())),'base64');
  await upload.setInputFiles({name:'Empty.xlsx',buffer:blank,mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  await dialog.locator('.problem').getByText(/no embedded Excel Data Model/).waitFor();
  assert.ok(await button('Import').isDisabled());
  const checks=await run(()=>{
    const result=[];
    for(const width of [1,2,3,4,5,6,7,8,9,10,12,16,21,32]){
      const per=Math.floor(64/width),rows=per*9+1;
      const n=Math.ceil(rows/per),bytes=new Uint8Array((5+n)*8),dv=new DataView(bytes.buffer);
      const write=(i,x)=>dv.setUint32(i*4,x,true);
      write(0,3);write(2,3);write(3,4);write(4,-1);write(5,rows);write(6,5);write(7,2);write(8,n);
      const values=seq(rows).map(j=>(j*1556071+813022301)%2**width);
      for(let j=0;j<rows;j++){
        const offset=(5+Math.floor(j/per))*8;
        dv.setBigUint64(offset,dv.getBigUint64(offset,true)|(BigInt(values[j])<<BigInt((j%per)*width)),true);
      }
      const seg=[{width,records:rows+6,min:2,hybrid:true,packedCount:rows}];
      const read=()=>storageIds(bytes,seg,rows+6);
      const wanted=[3,3,3,3,...values.map(v=>v+2),5,5];
      result.push(read().every((v,j)=>v===wanted[j]));
      write(4,-2);let refused=false;
      try{read()}catch{refused=true}
      result.push(refused);
    }
    return result;
  });
  assert.equal(checks.length,28);assert.ok(checks.every(Boolean));
  if(!process.env.MODEL_FILES){
    await press('Escape');
    await run(()=>{
      const rows=[['Code','1','2','3'],['Name','Ada','=1+2','Kim'],['Amount','2','3','11']];
      const table={name:'Agents',count:3,columns:rows.map(([name,...items])=>({name,items}))};
      const catalog={tables:[table],links:[],commands:["CREATE MEASURE 'Agents'[Gross]=SUM([Amount]);"],
        read:(c,n)=>c.items.slice(0,n).map(v=>c.name==='Name'?excelLiteral(v):v)};
      const state=storageSelection(catalog);
      selectStorageMeasure(catalog,state,table.name,'Gross');state[0].fields.add('Name');
      importStorage(catalog,storagePlan(catalog,state,table.name,true));
    });
    assert.deepEqual(await run(()=>[current().name,valueAt(0,2),raw(0,2),book.dataModel.measures[0].name]),['Agents','=1+2',"'=1+2",'Gross']);
    await press('Control+z');assert.equal(await run(()=>book.sheets.length),1);return;
  }
  await upload.setInputFiles(process.env.MODEL_FILES+'/dax15.xlsx');
  const report=get('Rebuild saved report');
  await report.waitFor({state:'visible'});
  assert.match(await report.textContent(),/5 of 5 measures/);
  await report.selectOption('0');
  assert.ok(await get('Invoice Quantity').isChecked());
  assert.ok(await get('Item Description').isChecked());
  await get('Invoice Quantity').uncheck();
  assert.ok(await button('Import').isDisabled());
  await get('Invoice Quantity').check();
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-report-select.png'});
  await button('Import').click();
  assert.equal(await run(()=>current().name),'PivotTable1');
  assert.equal(await run(()=>valueAt(2,11)),'6175');
  assert.equal(await run(()=>valueAt(3,1)),'');
  assert.equal(await run(()=>valueAt(3,2)),'1950');
  assert.equal(await run(()=>current().rows.flat().filter(v=>v.startsWith('=IFERROR(CUBEVALUE(')).length),55);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-report-result.png'});
  await press('Control+z');
  assert.equal(await run(()=>book.sheets.length),1);
  await menu('Data','Import model tables…');await upload.setInputFiles(process.env.MODEL_FILES+'/dax15.xlsx');
  await get('Add fields for measure').selectOption('Sum of Invoice Quantity');
  assert.equal(await get('Transaction table').inputValue(),'tblSales');
  assert.ok(await get('Invoice Quantity').isChecked());
  await get('Find a column').fill('invoice');
  await get('Invoice Date').check();
  await get('Find a column').fill('item');await get('Item Description').check();
  await get('Rows to import').fill('192');
  assert.ok(await button('Import').isDisabled());
  await get('Rows to import').fill('191');
  await get('Saved table').selectOption('2');
  await get('Customer Name').check();await button('Include keys').click();
  assert.match(await dialog.locator('.storage-links').textContent(),/tblCustomer/);
  await get('Saved table').selectOption('0');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-model-tables.png'});
  await p.setViewportSize({width:390,height:844});
  assert.ok(await dialog.evaluate(d=>d.scrollWidth<=d.clientWidth+1));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-model-tables-mobile.png'});
  await p.setViewportSize({width:1320,height:884});
  await button('Import').click();
  assert.equal(await dialog.count(),0,await dialog.count()?await dialog.locator('.problem').textContent():'');
  assert.deepEqual(await run(()=>[current().name,current().rows.length,book.dataModel.links.length]),['tblSales',192,2]);
  await press('Control+z');assert.deepEqual(await run(()=>[book.sheets.length,valueAt(0,0)]),[1,'Keep me']);
  await press('Control+y');
  await go('Sales!A2');await run(()=>writeCells(()=>set(0,1,'=CUBEVALUE("ThisWorkbookDataModel","[Measures].[Sum of Invoice Quantity]")')));
  assert.equal(await run(()=>valueAt(0,1)),'6175');
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/ModelImport.xlsx',file);
  await openFile('Projection.xlsx',file);await p.waitForFunction(()=>book.name==='Projection');
  assert.equal(await run(()=>valueAt(0,1)),'6175');
  assert.equal(await run(()=>book.dataModel.links.length),2);
  assert.equal(await run(()=>book.sheets[1].columnStyles[2].numFmt),'yyyy-mm-dd');
});
