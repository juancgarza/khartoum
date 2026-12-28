const {readFileSync,writeFileSync,mkdtempSync,rmSync}=require('node:fs');
const {join}=require('node:path');
const {tmpdir}=require('node:os');
const {execFileSync}=require('node:child_process');
const {unzipSync,strFromU8}=require('fflate');
const ExcelJS=require('exceljs');

require('./harness.cjs')('Structured references, filters, totals and table interchange',async({p,assert,run,go,press,menu,click,exportFile,openFile})=>{
  const directory=mkdtempSync(join(tmpdir(),'kh-table-'));
  try{
    await run(()=>loadBook({name:'Tack orders',index:0,sheets:[
      sheet('Order book',[[],['Barn','Item','Units','Unit price','Total'],['East','Shoes','3','22'],['West','Feed','2','12.5'],['East','Hay','4','14.5'],[],[],['Below the table']]),
      sheet('Report',[['=SUM(Orders[Total])','=SUBTOTAL(109,Orders[Total])','=SUM(Orders[[Units]:[Unit price]])','=AGGREGATE(9,0,Orders[Total])']])
    ]}));
    const report=()=>run(()=>[1,2,3,4].map(x=>model.getCell(1,1,x)?.text));
    await go('A2:E5');
    await menu('Insert','Table…');
    await p.fill('[aria-label="Table name"]','Orders');
    await p.getByLabel('Totals row').check();
    if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-create-table.png'});
    await p.click('.table-panel .primary');
    await go('E3');await p.keyboard.type('=[@Units]*[@[Unit price]]');await press('Enter');
    assert.deepEqual(await report(),['149','149','58','149']);
    assert.equal(await run(()=>raw(4,4)),'=[@Units]*[@[Unit price]]');
    assert.equal(await run(()=>valueAt(4,5)),'149');
    await p.click('#cell-A2 .table-button');
    await click('Clear');await p.locator('.filter-list label',{hasText:'East'}).click();await click('Apply');
    assert.deepEqual(await report(),['149','124','58','124']);
    assert.deepEqual(await run(()=>[valueAt(4,5),gridState.y.hidden(3),gridState.y.hidden(5),gridState.y.hidden(7)]),['124',true,false,false]);
    if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-structured-filter.png'});
    await run(()=>change(()=>current().hiddenRows=[4]));
    assert.deepEqual(await report(),['149','66','58','124']);
    const xlsx=await exportFile('Excel workbook (.xlsx)');
    const zip=unzipSync(xlsx),part=strFromU8(zip['xl/tables/table1.xml']);
    assert.match(part,/displayName="Orders"/);
    assert.match(part,/ref="A2:E6"/);
    assert.match(part,/<autoFilter ref="A2:E5"/);
    assert.match(part,/<filter val="East"/);
    assert.match(part,/totalsRowFunction="sum"/);
    assert.match(part,/<calculatedColumnFormula>\[\[#This Row\],\[Units\]\]\*\[\[#This Row\],\[Unit price\]\]<\/calculatedColumnFormula>/);
    const check=new ExcelJS.Workbook();
    await check.xlsx.load(xlsx);
    assert.equal(check.worksheets[0].getTable('Orders').table.tableRef,'A2:E6');
    assert.equal(check.worksheets[0].getCell('E6').result,66);
    assert.equal(check.worksheets[1].getCell('D1').result,124);
    assert.equal(check.worksheets[0].getRow(4).hidden,true);
    assert.equal(check.worksheets[0].getRow(5).hidden,true);
    assert.equal(check.worksheets[0].getRow(6).hidden,false);
    if(process.env.OPENPYXL){
      const path=join(directory,'orders.xlsx');
      writeFileSync(path,xlsx);
      execFileSync('python3',[join(__dirname,'table_fixture.py'),'check',path],{stdio:'inherit'});
    }
    const frozen=await run(()=>Array.from(excelBytes(true)));
    const fixed=unzipSync(Uint8Array.from(frozen));
    assert(!strFromU8(fixed['xl/tables/table1.xml']).includes('Formula'));
    assert(!strFromU8(fixed['xl/worksheets/sheet1.xml']).includes('<f>'));
    await openFile('Opened orders.xlsx',xlsx);
    await p.waitForFunction(()=>book.name==='Opened orders');
    assert.deepEqual(await report(),['149','66','58','124']);
    assert.deepEqual(await run(()=>[current().hiddenRows,Array.from(model.filteredRows[0]),current().tables.length,book.importWarnings]),[[4],[3],1,undefined]);
    await menu('Data','Clear filters (1)');
    assert.deepEqual(await report(),['149','91','58','149']);
    await run(()=>change(()=>delete current().hiddenRows));
    await go('C2');await p.keyboard.type('Qty');await press('Enter');
    assert.deepEqual(await run(()=>[raw(4,4),book.sheets[1].rows[0][2],current().tables[0].columns[4].formula]),
      ['=[@Qty]*[@[Unit price]]','=SUM(Orders[[Qty]:[Unit price]])','=[@Qty]*[@[Unit price]]']);
    await go('E5');await press('Tab');
    assert.equal(await p.inputValue('#address'),'A6');
    await run(()=>writeCells(()=>{set(0,5,'East');set(2,5,'2');set(3,5,'15')}));
    assert.equal(await run(()=>raw(4,5)),'=[@Qty]*[@[Unit price]]');
    assert.deepEqual(await report(),['179','179','75','179']);
    await go('E6');await press('Tab');
    assert.match(await p.textContent('#toast'),/contains data/);
    assert.equal(await run(()=>raw(0,7)),'Below the table');
    assert.deepEqual(await report(),['179','179','75','179']);
    await go('Orders[Qty]');
    assert.equal(await p.inputValue('#address'),'C3:C6');
    await p.click('#cell-C2 .table-button');await click('Sort Z → A');
    assert.equal(await run(()=>valueAt(2,2)),'4');
    assert.equal(await run(()=>valueAt(4,2)),'58');
    await p.click('#cell-E7 .table-button');await click('Average');
    assert.equal(await run(()=>valueAt(4,6)),'44.75');
    assert.equal(await run(()=>model.getCell(1,1,1).text),'179');
    await go('B3');await menu('Data','Table settings…');
    await p.fill('[aria-label="Table name"]','Sales');
    await p.click('.table-panel .primary');
    assert.equal(await run(()=>book.sheets[1].rows[0][0]),'=SUM(Sales[Total])');
    assert.deepEqual(await report(),['179','179','75','179']);
    await run(()=>convertTable(current().tables[0]));
    assert.equal(await run(()=>current().tables.length),0);
    assert.equal(await run(()=>book.sheets[1].rows[0][0]),"=SUM('Order book'!$E$3:$E$6)");
    assert.deepEqual(await report(),['179','179','75','179']);
    await press('Control+z');
    assert.equal(await run(()=>current().tables[0].name),'Sales');
    assert.deepEqual(await report(),['179','179','75','179']);
    if(process.env.OPENPYXL){
      const path=join(directory,'other.xlsx');
      execFileSync('python3',[join(__dirname,'table_fixture.py'),'write',path],{stdio:'inherit'});
      await openFile('External.xlsx',readFileSync(path));
      await p.waitForFunction(()=>book.name==='External');
      assert.deepEqual(await run(()=>[current().tables.length,valueAt(3,3),valueAt(3,4),valueAt(3,5),valueAt(6,0)]),[1,'10','18','28','28']);
      await run(()=>writeCells(()=>set(1,3,'9')));
      assert.deepEqual(await run(()=>[valueAt(3,3),valueAt(3,5),valueAt(6,0)]),['45','63','63']);
    }
  }finally{rmSync(directory,{recursive:true,force:true})}
});
