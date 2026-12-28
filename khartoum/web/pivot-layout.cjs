const {execFileSync}=require('node:child_process'),fs=require('node:fs');
require('./harness.cjs')('Pivot field layout, subtotal drill-down and Excel export',async({p,assert,run,go,menu,press})=>{
  await run(()=>{
    loadBook({name:'Branches',index:0,sheets:[sheet('Sales',[
      ['Region','Store','Product','Sales','Units'],
      ['East','Alpha','Rope','10','2'],['East','Alpha','Hay','30','6'],['East','Beta','Rope','50','5'],
      ['West','Gamma','Hay','40','4'],['West','Gamma','Rope','20','2']
    ])]});
    createTable([0,0,4,5],'Orders',{totals:true});
  });
  await go('A1');
  await menu('Data','Pivot table…');
  const editor=p.locator('.pivot-editor');
  const box=label=>editor.getByLabel(label,{exact:true});
  const pick=(label,value)=>box(label).selectOption(value);
  await pick('Column field','2');
  await editor.getByText('Add row field').click();await pick('Row field 2','1');
  await pick('Value field','3');await editor.getByText('Add value').click();
  await pick('Value field 2','4');await pick('Summarize by 2','SUM');await pick('Show as 2','percentOfCol');
  await editor.getByText('Preview',{exact:true}).click();
  assert.equal(await editor.locator('.problem').textContent(),'');
  assert.match(await editor.locator('.summary-sample').textContent(),/100\.0%/);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-pivot-desktop.png'});
  await p.setViewportSize({width:390,height:844});
  assert.equal(await editor.evaluate(el=>el.scrollWidth<=el.clientWidth+1),true);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-pivot-phone.png'});
  assert.equal(await run(()=>book.sheets.length),1);
  await editor.locator('.primary').click();
  await p.setViewportSize({width:1320,height:884});
  assert.deepEqual(await run(()=>[raw(0,4),raw(1,4),valueAt(2,4),valueAt(4,4),valueAt(6,4),valueAt(6,7),valueAt(7,7)]),
    ['East','Total','60','30','90','150','1']);
  assert.ok(Math.abs(+await run(()=>valueAt(3,2))-2/9)<1e-12);
  await run(()=>{
    change(()=>{
      set(9,0,'=GETPIVOTDATA("Sales",A1,"Region","East","Product","Rope")');
      set(9,1,'=GETPIVOTDATA("Sum of Sales",A1,"Store","Gamma","Region","West","Product","Hay")');
      set(9,2,'=GETPIVOTDATA("Units",A1,"Region","East","Store","Alpha","Product","Rope")');
      set(9,3,'=GETPIVOTDATA("Sales",A1)');
      set(9,4,'=GETPIVOTDATA("Sales",A1,"Store","Hidden")');
    });
  });
  const check=async(expected=[60,40,2/9,150,'#REF!'])=>{
    const results=await run(()=>seq(5).map(y=>valueAt(9,y)));
    for(const [j,value] of expected.entries()){
      if(typeof value==='string')assert.equal(results[j],value);
      else assert.ok(Math.abs(+results[j]-value)<1e-12,results+' · '+j+' · '+value);
    }
  };
  await check();
  const bytes=Buffer.from(await run(()=>toBase64(excelBytes())),'base64');
  if(process.env.PIVOT_FIXTURE)fs.writeFileSync(process.env.PIVOT_FIXTURE,bytes);
  if(process.env.OPENPYXL)execFileSync('python3',['-c',`
import sys,openpyxl
from io import BytesIO
b=BytesIO(sys.stdin.buffer.read())
s=openpyxl.load_workbook(b,data_only=True)['Pivot']
p=s._pivots[0]
assert p.name=='PivotTable1' and p.location.ref=='A1:H8'
assert len(p.rowFields)==2 and [f.x for f in p.colFields]==[2,-2]
assert p.dataFields[1].showDataAs=='percentOfCol'
assert p.cache.cacheSource.worksheetSource.name=='Orders'
assert p.cache.recordCount==len(p.cache.records.r)==5
assert s['J1'].value==60 and s['J4'].value==150
`],{input:bytes});
  assert.equal(await run(()=>Object.keys(unpackWorkbook(excelBytes(true))).some(k=>k.startsWith('xl/pivot'))),false);
  await run(()=>loadBook(fromExcel(excelBytes(),'Round trip')));
  await check();
  await go('A1');await menu('Data','Refresh pivot table');
  await check();
  await run(()=>{switchTo(0);writeCells(()=>set(3,1,'20'));switchTo(1)});
  await check([70,40,2/9,160,'#REF!']);
  await go('C5');await p.locator('#cell-C5').dblclick();
  assert.deepEqual(await run(()=>[book.index,current().tables[0].range,raw(3,1),raw(3,2)]),[2,[0,0,4,2],'20','50']);
  await press('Control+z');
  await check([70,40,2/9,160,'#REF!']);
  await go('B4');
  assert.match(await run(()=>{
    try{writeCells(()=>set(1,3,'forged'))}catch(e){return e.message}
  }),/PivotTable/);
  assert.match(await run(()=>{
    try{shiftGrid('column',false)}catch(e){return e.message}
  }),/PivotTable/);
  await go('A1');await run(()=>shiftGrid('row',false,2));
  assert.deepEqual(await run(()=>[pivotAt(2,3).range,pivotAt(2,3).first,raw(9,2),valueAt(9,2)]),
    [[0,2,7,9],[2,4],'=GETPIVOTDATA("Sales",A3,"Region","East","Product","Rope")','70']);
  await go('C5');await menu('Data','Refresh pivot table');
  assert.deepEqual(await run(()=>[raw(2,4).includes('$A5'),valueAt(2,4),valueAt(9,2)]),[true,'20','70']);
  await run(()=>{
    writeCells(()=>set(2,10,'Keep'));
    switchTo(0);const table=tableAt(2,2);addTableRow(table);
    writeCells(()=>['North','Delta','Hay','65','1'].forEach((v,x)=>set(x,6,v)));
    switchTo(1);
  });
  assert.match(await run(()=>{
    try{refreshPivot(pivotAt(2,4))}catch(e){return e.message}
  }),/Move existing data at C11/);
  assert.equal(await run(()=>valueAt(2,10)),'Keep');
  await go('C5');await menu('Data','Convert pivot to cells…');
  await p.getByRole('button',{name:'Convert',exact:true}).click();
  assert.deepEqual(await run(()=>[!!pivotAt(2,4),valueAt(9,2),valueAt(2,4)]),[false,'#REF!','20']);
  await press('Control+z');
  assert.equal(await run(()=>valueAt(9,2)),'70');
});
